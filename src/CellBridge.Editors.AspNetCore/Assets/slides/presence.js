import { canvas, fields, findLines, notesPane, rail, stage, thumbnails } from './dom.js';
import { busy } from './guards.js';
import { interaction, model, selection } from './state.js';
import { thumbnailButton } from './thumbnails.js';

function savedText(paragraph) {
    // Textarea offsets count a CRLF as a single character.
    return (paragraph.saved ?? paragraph.text).replace(/\r\n?/g, '\n');
}

// Peers share the saved revision, but each textarea may have its own draft.
// Preserve the common prefix and suffix. As in Word, snap positions inside
// the changed span to its end without sending any draft text.
function mapSelection({ anchor, head }, from, to) {
    if (from === to) return { anchor, head };
    let start = 0, before = from.length, after = to.length;
    while (start < before && start < after && from[start] === to[start]) start++;
    while (before > start && after > start && from[before - 1] === to[after - 1]) {
        before--;
        after--;
    }
    const map = offset => offset <= start ? offset : after + Math.max(0, offset - before);
    return { anchor: map(anchor), head: map(head) };
}

function read() {
    const slide = model.index;
    const shapes = model.deck?.slides[slide]?.shapes;
    if (model.presenting || !shapes) return null;
    if (notesPane.contains(document.activeElement)) return { slide };

    const field = fields.get(selection.paragraph);
    if (field) {
        const shape = shapes.findIndex(item => item.paragraphs.includes(selection.paragraph));
        if (shape < 0) return { slide };
        if (selection.paragraph.initial) return { slide, shape };
        const paragraph = shapes[shape].paragraphs.indexOf(selection.paragraph);
        const { selectionStart: start, selectionEnd: end, selectionDirection } = field;
        const offsets = selectionDirection === 'backward' ? { anchor: end, head: start } : { anchor: start, head: end };
        return { slide, shape, paragraph, ...mapSelection(offsets, field.value, savedText(selection.paragraph)) };
    }

    // Read-only paragraphs and tables have no editor fields or selection metadata.
    const native = document.getSelection();
    const line = native?.focusNode?.parentElement?.closest('.shape-text > p, .shape-table td:not([data-row])');
    if (line && canvas.contains(line) && line.contains(native.anchorNode)) {
        const shape = [...canvas.children].indexOf(line.closest('.shape'));
        if (line.matches('td')) {
            const row = line.parentElement.rowIndex;
            const cell = shapes[shape]?.table?.rows[row]?.cells[line.cellIndex];
            if (cell) return { slide, shape, row, column: cell.column };
        } else if (native.anchorNode === native.focusNode) {
            const paragraph = [...line.parentElement.children].indexOf(line);
            if (shapes[shape]?.paragraphs[paragraph])
                return { slide, shape, paragraph, anchor: native.anchorOffset, head: native.focusOffset };
        }
    }

    const shape = shapes.indexOf(selection.shape ?? selection.objects.at(-1));
    if (shape < 0) return { slide };
    if (!selection.cell) return { slide, shape };
    const { row, column } = selection.cell;
    return { slide, shape, row, column };
}

function resolve(location) {
    if (!location || model.presenting) return;
    const { slide, shape, row, column, paragraph, anchor, head } = location;
    if (![slide, shape, row, column, paragraph, anchor, head].every(value =>
        value === undefined || Number.isSafeInteger(value) && value >= 0)) return;
    const page = model.deck?.slides[slide];
    if (!page || (row === undefined) !== (column === undefined) || (anchor === undefined) !== (head === undefined) ||
        head !== undefined && paragraph === undefined) return;
    if (shape === undefined) return row === undefined && paragraph === undefined ? { page } : undefined;
    const object = page.shapes[shape];
    if (!object) return;
    if (row !== undefined) {
        if (paragraph !== undefined) return;
        // Only merged anchors have cells in the model and in the rendered table.
        const cell = object.table?.rows[row]?.cells.findIndex(item => item.column === column);
        if (cell >= 0) return { object, cell };
        return;
    }
    if (paragraph === undefined) return { object };
    const text = object.paragraphs[paragraph];
    if (!text) return;
    if (head === undefined) return { object, text };
    const saved = savedText(text);
    if (Math.max(anchor, head) > saved.length) return;
    // The target may be on another slide with no mounted textarea yet.
    return { object, text, offsets: mapSelection(location, saved, text.text.replace(/\r\n?/g, '\n')) };
}

function describe(location) {
    const target = resolve(location);
    if (!target) return '';
    const slide = 'Slide ' + (location.slide + 1);
    const { object, cell, text } = target;
    if (!object) return slide;
    if (cell !== undefined) {
        let letters = '';
        for (let i = location.column + 1; i > 0; i = Math.floor((i - 1) / 26))
            letters = String.fromCharCode(65 + (i - 1) % 26) + letters;
        return slide + ' · Table, ' + letters + (location.row + 1);
    }
    const kind = object.table ? 'Table' : object.chart ? 'Chart' : object.drawing?.image != null ? 'Picture' :
        text ? 'Text box' : 'Shape';
    return slide + ' · ' + kind + ' ' + (location.shape + 1) +
        (text && object.paragraphs.length > 1 ? ', paragraph ' + (location.paragraph + 1) : '');
}

function elementFor(location, target) {
    if (!target.object) return canvas;
    if (target.text) return findLines.get(target.text);
    // The renderer keeps one canvas child per shape, even in viewing mode.
    const box = canvas.children[location.shape];
    if (target.cell !== undefined) return box?.querySelector('.shape-table')?.rows[location.row]?.cells[target.cell];
    return box;
}

function viewport(element) {
    const rect = element.getBoundingClientRect();
    if (element !== stage && element !== rail) return rect;
    // Keep markers and jump targets clear of the zoomed stage's scrollbars.
    const left = rect.left + element.clientLeft, top = rect.top + element.clientTop;
    return { left, top, right: left + element.clientWidth, bottom: top + element.clientHeight };
}

function clipTo(...elements) {
    const bounds = elements.map(viewport);
    return {
        left: Math.max(...bounds.map(rect => rect.left)), top: Math.max(...bounds.map(rect => rect.top)),
        right: Math.min(...bounds.map(rect => rect.right)), bottom: Math.min(...bounds.map(rect => rect.bottom)),
    };
}

function textMarkers(line, field, { anchor, head }, clip) {
    const node = field ? line.querySelector('.paragraph-mirror')?.firstChild : line.firstChild;
    const range = document.createRange();
    if (!node || !range.getClientRects || Math.max(head, anchor) > node.length) return [];
    const translate = rect => ({
        left: rect.left - (field?.scrollLeft ?? 0), right: rect.right - (field?.scrollLeft ?? 0),
        top: rect.top - (field?.scrollTop ?? 0), bottom: rect.bottom - (field?.scrollTop ?? 0),
    });
    range.setStart(node, head);
    range.collapse(true);
    const caret = range.getClientRects()[0];
    const result = caret ? [{ kind: 'caret', rect: translate(caret), clip }] : [];
    if (clip && anchor !== head) {
        // Bound range measurement for long paragraphs, keeping the head visible.
        const start = head + Math.sign(anchor - head) * Math.min(Math.abs(anchor - head), 4096);
        range.setStart(node, Math.min(head, start));
        range.setEnd(node, Math.max(head, start));
        const rects = range.getClientRects();
        for (let i = 0; i < rects.length && result.length < 96; i++) {
            const rect = translate(rects[head < anchor ? i : rects.length - 1 - i]);
            if (rect.left < rect.right && rect.bottom > clip.top && rect.top < clip.bottom)
                result.push({ kind: 'selection', rect, clip, label: false });
        }
    }
    return result;
}

function markers(location) {
    const target = resolve(location);
    if (!target) return [];
    if (location.slide !== model.index || !target.object) {
        const preview = thumbnails.get(thumbnailButton(location.slide))?.preview;
        return preview ? [{ kind: 'range', rect: preview.getBoundingClientRect(), clip: viewport(rail) }] : [];
    }
    const element = elementFor(location, target);
    if (!element || element.hidden) return [];
    const clip = target.text ? clipTo(stage, canvas, element.parentElement, element) : clipTo(stage, canvas);
    if (location.head !== undefined) {
        const text = textMarkers(element, fields.get(target.text), target.offsets, clip);
        if (text.length) return text;
    }
    const { left, top, right, bottom } = element.getBoundingClientRect();
    // A horizontal or vertical line has one zero dimension.
    return [{ kind: 'range', rect: { left, top, right: Math.max(left + 2, right), bottom: Math.max(top + 2, bottom) }, clip }];
}

function observe(notify) {
    const edits = new MutationObserver(notify);
    edits.observe(canvas, { childList: true, subtree: true, attributes: true,
        attributeFilter: ['style', 'data-selected', 'data-active', 'data-cell-selected', 'aria-label'] });
    const resize = typeof ResizeObserver === 'function' && new ResizeObserver(notify);
    if (resize) for (const element of [stage, canvas, rail]) resize.observe(element);
    return () => {
        edits.disconnect();
        if (resize) resize.disconnect();
    };
}

export function createSlidePresence(selectSlide) {
    function jump(location) {
        const target = resolve(location);
        if (!target) return 'This position is unavailable in this presentation.';
        if (location.slide !== model.index) {
            // Normal slide navigation can commit a cell editor or close a draft.
            if (busy() || interaction.cancelDrawing) return 'Finish the current edit before switching slides.';
            selectSlide(location.slide);
        }
        const element = elementFor(location, target);
        if (!element || element.hidden) return 'This object is unavailable on the slide.';
        const field = fields.get(target.text);
        const bounds = () => location.head === undefined ? element.getBoundingClientRect() :
            textMarkers(element, field, target.offsets)[0]?.rect ?? element.getBoundingClientRect();
        // Reveal the head inside nested text scrollers first, then use the stage
        // below the toolbar. Leave the local selection and focus alone.
        for (const scroller of [field, target.text && element.parentElement, stage]) {
            if (!scroller) continue;
            const rect = bounds();
            const view = viewport(scroller);
            if (rect.left < view.left || rect.right >= view.right)
                scroller.scrollLeft += (rect.left + rect.right - view.left - view.right) / 2;
            if (rect.top < view.top || rect.bottom > view.bottom)
                scroller.scrollTop += (rect.top + rect.bottom - view.top - view.bottom) / 2;
        }
        const rect = bounds();
        const clip = clipTo(stage, canvas);
        if (clip.bottom <= clip.top || clip.right <= clip.left || rect.right < clip.left || rect.left > clip.right ||
            rect.bottom < clip.top || rect.top > clip.bottom) return 'This position is outside the visible slide.';
        return true;
    }

    return { read, describe, markers, observe, jump };
}
