import { drafts, inlineDraft } from './access.js';
import { chrome, controls, review, statusBar } from './controls.js';
import { model } from './document/sources.js';
import { view } from './session.js';
import { editorScrollInsets } from './viewport.js';

const maxPosition = 16_777_216; // BrowserPresenceLocation.MaxTextOffset
const maxSelectionRuns = 96;

// Wire offsets refer to the saved document. Match paragraphs by their local
// editor keys so uncommitted edits elsewhere don't move a peer's cursor.
const paragraphs = new WeakMap();
function paragraph(doc, key) {
    let index = paragraphs.get(doc);
    if (!index) {
        index = new Map();
        doc.forEach((block, pos) => {
            if (block.isTextblock && block.attrs.key != null)
                index.set(block.attrs.key, index.has(block.attrs.key) ? null : { block, pos });
        });
        paragraphs.set(doc, index);
    }
    return index.get(key);
}

function project(pos, source, target) {
    if (!Number.isInteger(pos) || pos < 0 || pos > maxPosition || pos > source.content.size) return;
    const point = source.resolve(pos);
    if (!point.parent.isTextblock || point.depth !== 1) return;
    if (source === target) return pos;
    const match = paragraph(target, point.parent.attrs.key);
    if (!match) return;
    const before = point.parent.content, after = match.block.content;
    let offset = point.parentOffset;
    if (before.size !== after.size) {
        // Inside new text the nearest shared position is its insertion point.
        const end = before.findDiffEnd(after);
        const start = Math.min(before.findDiffStart(after), end.a, end.b);
        if (offset > start) offset = Math.max(start, end.b + Math.max(0, offset - end.a));
    }
    const mapped = match.pos + 1 + Math.min(offset, after.size);
    if (mapped <= maxPosition) return mapped;
}

function projectRange(location, source, target) {
    if (!location || !source || !target || view.composing || inlineDraft()) return;
    const head = project(location.head, source, target);
    if (head == null) return;
    const anchor = location.anchor === location.head ? head : project(location.anchor, source, target);
    if (anchor != null) return { anchor, head };
}

// Each table is an opaque body block. Cell edits have a separate text editor.
// Count nested tables in document order, skipping copies of repeating headers.
function tables() {
    return view.dom.querySelectorAll('table.word-table:not([inert] *)');
}

function cellLocation(cell) {
    const table = Array.prototype.indexOf.call(tables(), cell.closest('table'));
    if (table < 0 || cell.closest('[inert]')) return null;
    return { table, row: Number(cell.dataset.row), column: Number(cell.dataset.column) };
}

function cellAt({ table, row, column }) {
    if (![table, row, column].every(Number.isInteger)) return;
    return tables()[table]?.querySelector(
        `:scope > :is(thead, tbody) > tr:not([inert]) > [data-row="${row}"][data-column="${column}"]:not([inert] *)`);
}

function bodyText(node) {
    if (!view.dom.contains(node)) return false;
    const element = node.nodeType === Node.ELEMENT_NODE ? node : node.parentElement;
    const preview = element.closest('[contenteditable="false"], .ProseMirror-widget');
    return !preview || preview === view.dom;
}

function read() {
    if (drafts.review || drafts.comment) return null;
    if (drafts.object) return drafts.object.kind === 'text' && drafts.object.cell
        ? cellLocation(drafts.object.cell) : null;
    const selection = document.getSelection();
    const focus = selection?.focusNode;
    const cell = document.activeElement?.closest('td, th') ??
        (focus?.nodeType === Node.ELEMENT_NODE ? focus : focus?.parentElement)?.closest('td, th');
    if (cell && view.dom.contains(cell)) return cellLocation(cell);
    if (selection?.rangeCount !== 1 || !bodyText(selection.anchorNode) || !bodyText(selection.focusNode) ||
        view.dom.contains(document.activeElement) && !bodyText(document.activeElement)) return null;

    // In viewing mode the browser can select text without focusing the editor
    // or updating ProseMirror's initial selection.
    const anchor = view.posAtDOM(selection.anchorNode, selection.anchorOffset);
    const head = view.posAtDOM(selection.focusNode, selection.focusOffset);
    return projectRange({ anchor, head }, view.state.doc, model.baseline) ?? null;
}

function viewport() {
    const { top, bottom } = editorScrollInsets().scrollThreshold;
    return {
        top, bottom: document.documentElement.clientHeight - bottom,
        left: 0, right: document.documentElement.clientWidth,
    };
}

function caret({ anchor, head }) {
    const rect = view.coordsAtPos(head, head > anchor ? -1 : 1);
    if (rect.bottom > rect.top) return rect;
}

function measureRun(range, pos, side, remaining) {
    let { node, offset } = view.domAtPos(pos, side);
    // A widget can occupy the DOM boundary without consuming a position.
    if (node.nodeType !== Node.TEXT_NODE) {
        ({ node, offset } = view.domAtPos(pos + side, -side));
        offset -= side;
    }
    if (node.nodeType !== Node.TEXT_NODE || offset < 0 || offset > node.length) return 0;
    const length = Math.min(remaining, side > 0 ? node.length - offset : offset);
    range.setStart(node, side > 0 ? offset : offset - length);
    range.setEnd(node, side > 0 ? offset + length : offset);
    return length;
}

function markers(saved) {
    if (saved?.table != null) {
        const cell = cellAt(saved);
        if (!cell) return [];
        const clip = viewport();
        const wrap = cell.closest('.word-table-wrap').getBoundingClientRect();
        clip.left = Math.max(clip.left, wrap.left);
        clip.right = Math.min(clip.right, wrap.right);
        return [{ kind: 'range', rect: cell.getBoundingClientRect(), clip }];
    }
    const location = projectRange(saved, model.baseline, view.state.doc);
    if (!location) return [];
    const clip = viewport();
    const rect = caret(location);
    const result = rect ? [{ kind: 'caret', rect, clip }] : [];
    const { anchor, head } = location;
    if (anchor === head) return result;

    // Measure text runs from the head toward the anchor. A single DOM range
    // across paragraphs would also highlight page gaps, widgets and tables.
    const side = Math.sign(anchor - head);
    const range = document.createRange();
    let pos = head;
    let remaining = Math.min(Math.abs(anchor - head), 4096);
    for (let step = 0; remaining && step < maxSelectionRuns; step++) {
        const length = measureRun(range, pos, side, remaining);
        // Paragraph boundaries and protected leaf nodes occupy one position.
        pos += side * (length || 1);
        remaining -= length || 1;
        if (!length) continue;
        const rects = range.getClientRects();
        for (let index = 0; index < rects.length; index++) {
            const rect = rects[side > 0 ? index : rects.length - index - 1];
            if (rect.right <= rect.left || rect.bottom <= clip.top || rect.top >= clip.bottom) continue;
            result.push({ kind: 'selection', rect, clip, label: false });
            if (result.length >= maxSelectionRuns) return result;
        }
    }
    return result;
}

function jump(saved) {
    const cell = saved?.table != null && cellAt(saved);
    const location = cell || projectRange(saved, model.baseline, view.state.doc);
    if (!location) return 'This position is unavailable in this document.';
    if (cell) cell.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'instant' });
    const measure = () => cell ? cell.getBoundingClientRect() : caret(location);
    const rect = measure();
    const clip = viewport();
    const unavailable = 'This position is not visible in the current layout.';
    if (!rect || clip.bottom <= clip.top || !clip.right) return unavailable;
    window.scrollBy({
        top: (rect.top + rect.bottom - clip.top - clip.bottom) / 2,
        left: rect.left < 0 || rect.right > clip.right ? rect.left - clip.right / 2 : 0,
        behavior: 'instant',
    });
    const target = measure();
    return target && target.bottom > clip.top && target.top < clip.bottom &&
        target.right >= clip.left && target.left <= clip.right ? true : unavailable;
}

function observe(notify) {
    const refresh = () => notify();
    controls.editor.addEventListener('word-pagination', refresh);
    const sizes = window.ResizeObserver && new ResizeObserver(refresh);
    for (const element of [controls.editor, chrome, statusBar, review.panel]) sizes?.observe(element);
    const changes = new MutationObserver(refresh);
    changes.observe(view.dom, { subtree: true, childList: true, characterData: true });
    return () => {
        controls.editor.removeEventListener('word-pagination', refresh);
        sizes?.disconnect();
        changes.disconnect();
    };
}

export const wordPresence = {
    read, markers, jump, observe,
    describe(location) {
        if (location?.table != null) return cellAt(location)
            ? `Table ${location.table + 1}, row ${location.row + 1}, column ${location.column + 1}` : '';
        const target = projectRange(location, model.baseline, view.state.doc);
        return target ? `Paragraph ${view.state.doc.resolve(target.head).index(0) + 1}` : '';
    },
};
