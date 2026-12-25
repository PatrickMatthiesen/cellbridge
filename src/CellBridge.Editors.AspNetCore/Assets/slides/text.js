import { bindFontPicker } from '../editor-fonts.js';
import { cellFormatReason, rangeForCells, selectedCellElement, tableEdit } from './cell-range.js';
import {
    addTextButton, alignments, boxControls, colorInput, fields, findLines, fontInput, formatTools, lists, marks,
    objects, previews, sizeInput, slideAlignButton, spacingInput, textTools, textToolsButton, thumbnails,
} from './dom.js';
import { bindToolbarMenu, menuIcon } from './menus.js';
import { layoutText, layoutTextBox } from './drawing.js';
import { selectedTextFormat, showSize, updateFormatControls, updateTextTools } from './formatting.js';
import { canOpenSlidePanel, mayAuthor } from './guards.js';
import { history, record } from './history.js';
import {
    editableSize, isMixedProperty, prepareParagraph, textBoxValue, textSelection, trackChange,
} from './paragraphs.js';
import { canAddShapeText, canTransform, emuPerPoint, objectSelectionModifier } from './shapes.js';
import { interaction, model, saveState, selection } from './state.js';
import { updateDraftWarning } from './status.js';
import { thumbnailButton } from './thumbnails.js';

export function paragraphLabel(slide, shape, number, paragraph, placeholder) {
    let label = placeholder;
    if (placeholder === 'Heading' || placeholder === 'Content') {
        const counterpart = slide.shapes.find(other => other !== shape && other.placeholder === placeholder && other.x !== shape.x);
        if (counterpart) label = `${shape.x < counterpart.x ? 'Left' : 'Right'} ${placeholder.toLowerCase()}`;
    }
    return label && shape.paragraphs.length === 1 ? label :
        `${label ?? `Text box ${number + 1}`}, paragraph ${paragraph + 1}`;
}

export function nearestField(shape, { clientX, clientY }) {
    let nearest, distance = Infinity;
    for (const paragraph of shape.paragraphs) {
        const field = fields.get(paragraph);
        if (!field || field.readOnly) continue;
        if (shape.paragraphs.length === 1) return field;
        const { left, right, top, bottom } = field.getBoundingClientRect();
        const gap = Math.hypot(Math.max(left - clientX, 0, clientX - right),
            Math.max(top - clientY, 0, clientY - bottom));
        if (gap < distance) {
            nearest = field;
            distance = gap;
        }
    }
    return nearest;
}

export function createTextEditor({ moveHistory, notifyChange, runEdit, selectObject }) {
    const placeholderPrompts = {
        Title: 'Click to add title', Subtitle: 'Click to add subtitle', Content: 'Click to add content',
        Heading: 'Click to add heading', Caption: 'Click to add caption',
    };

    function setText(paragraph, text) {
        paragraph.text = text;
        trackChange(paragraph);
        const preview = previews.get(paragraph);
        if (preview) preview.textContent = text;
        const field = fields.get(paragraph);
        if (field) {
            field.parentElement.dataset.text = text;
            const mirror = field.parentElement.querySelector('.paragraph-mirror');
            if (mirror) mirror.textContent = text.replace(/\r\n?/g, '\n') + '\u200b';
        } else {
            const line = findLines.get(paragraph);
            if (line) line.textContent = text;
        }
    }

    function selectParagraph(paragraph) {
        if (paragraph && selection.objects.length > 1) return;
        if (paragraph === selection.paragraph) return;
        if (paragraph && selection.cell) selectObject(undefined);
        fields.get(selection.paragraph)?.parentElement.removeAttribute('data-active');
        selection.paragraph = paragraph;
        fields.get(paragraph)?.parentElement.setAttribute('data-active', '');
        updateFormatControls(true);
    }

    function updateParagraphStyle(paragraph) {
        const field = fields.get(paragraph);
        if (field) layoutText(field.parentElement, paragraph);
        const preview = previews.get(paragraph);
        if (preview) layoutText(preview, paragraph);
    }

    function setFormat(paragraph, key, value, force) {
        paragraph.format[key] = value;
        if (force && isMixedProperty(paragraph, key)) paragraph.forceFormat.add(key);
        else paragraph.forceFormat.delete(key);
        trackChange(paragraph);
        updateParagraphStyle(paragraph);
        if (paragraph === selection.paragraph) updateFormatControls();
    }

    function applyFormat(key, after, restoreFocus = true) {
        const paragraph = selection.paragraph;
        if (!model.canEdit || model.presenting || saveState.authoring) return;
        if (!paragraph) {
            if (!selection.cell || key === 'list' || cellFormatReason()) return;
            if (!canOpenSlidePanel()) {
                updateFormatControls(true);
                return;
            }
            const { row, column } = selection.cell;
            const address = row === selection.anchor.row && column === selection.anchor.column ? { row, column } : rangeForCells();
            if (restoreFocus) selectedCellElement()?.focus({ preventScroll: true });
            void runEdit(tableEdit('tableTextFormat', { ...address, tableFormat: { [key]: after } }));
            return;
        }
        const before = paragraph.format[key];
        const wasForced = paragraph.forceFormat.has(key);
        const force = isMixedProperty(paragraph, key);
        if (before !== after || force && !wasForced) {
            interaction.typing = null;
            record({ slide: model.index, paragraph, key, before, after, wasForced, force });
            setFormat(paragraph, key, after, force);
            notifyChange();
        }
        if (restoreFocus) fields.get(paragraph).focus({ preventScroll: true });
    }

    function edit(event, paragraph, beforeSelection) {
        const field = event.target;
        if (saveState.authoring || selection.objects.length > 1) {
            field.value = paragraph.text;
            return;
        }
        const text = field.value;
        if (text === paragraph.text) return;

        const previous = history.at(-1);
        if (!interaction.typing || previous?.paragraph !== paragraph || interaction.typing.type !== event.inputType ||
            event.timeStamp - interaction.typing.time > 800 || interaction.typing.end !== field.selectionStart - (event.data?.length ?? 0)) {
            record({ slide: model.index, paragraph, before: paragraph.text, after: text, beforeSelection });
        } else {
            previous.after = text;
        }
        history.at(-1).afterSelection = textSelection(field);
        interaction.typing = { type: event.inputType, time: event.timeStamp, end: field.selectionStart };
        setText(paragraph, text);
        notifyChange();
    }

    function editor(shape, paragraph, label, prompt) {
        const wrapper = document.createElement('div');
        wrapper.className = 'paragraph';
        wrapper.dataset.text = paragraph.text;
        const field = document.createElement('textarea');
        field.rows = 1;
        field.readOnly = Boolean(saveState.authoring);
        field.maxLength = 32767;
        field.value = paragraph.text;
        field.placeholder = prompt;
        field.setAttribute('aria-label', label);
        let beforeSelection;
        field.addEventListener('input', event => {
            edit(event, paragraph, beforeSelection);
            beforeSelection = undefined;
        });
        field.addEventListener('focus', () => selectParagraph(paragraph));
        field.addEventListener('click', event => {
            if (saveState.authoring || objects.has(shape) && objectSelectionModifier(event, shape)) return;
            selectObject(objects.has(shape) ? shape : undefined);
            selectParagraph(paragraph);
        });
        field.addEventListener('blur', () => { interaction.typing = null; });
        field.addEventListener('compositionstart', () => { interaction.composingField = field; });
        field.addEventListener('compositionend', () => { if (interaction.composingField === field) interaction.composingField = null; });
        field.addEventListener('beforeinput', event => {
            if (event.inputType === 'historyUndo' || event.inputType === 'historyRedo') {
                event.preventDefault();
                moveHistory(event.inputType === 'historyRedo');
            } else beforeSelection = textSelection(field);
        });
        fields.set(paragraph, field);
        wrapper.append(field);
        if (model.presenceScope) {
            // Textarea contents cannot be measured with a DOM Range. Keep a text node
            // in the same grid cell, isolated from sizing and native selection.
            const mirror = document.createElement('span');
            mirror.className = 'paragraph-mirror';
            mirror.setAttribute('aria-hidden', 'true');
            mirror.style.cssText = 'grid-area:1/1;contain:strict;visibility:hidden;user-select:none';
            mirror.textContent = field.value + '\u200b';
            wrapper.append(mirror);
        }
        layoutText(wrapper, paragraph);
        return wrapper;
    }

    function beginShapeText(shape, input) {
        const box = objects.get(shape);
        if (!box || !mayAuthor() || selection.objects.length > 1 || !canAddShapeText(shape)) return;
        selectObject(shape);
        if (!shape.paragraphs.length) {
            // Until the first save there is no native paragraph to address.
            const paragraph = { text: '', readOnly: false, initial: true };
            prepareParagraph(shape, paragraph);
            shape.paragraphs.push(paragraph);
            const slide = model.deck.slides[model.index];
            const number = slide.shapes.indexOf(shape);
            box.classList.remove('decoration');
            if (canTransform(shape, 'move')) box.classList.add('movable');
            renderShapeText(box, slide, shape, number, false, true);
            const preview = thumbnails.get(thumbnailButton(model.index))?.preview.children[number];
            if (preview) renderShapeText(preview, slide, shape, number, true, false);
        }
        const paragraph = shape.paragraphs[0];
        const field = fields.get(paragraph);
        field.focus({ preventScroll: true });
        if (input) {
            field.setRangeText(input, 0, 0, 'end');
            edit({ target: field, data: input, inputType: 'insertText', timeStamp: performance.now() }, paragraph, [0, 0]);
        }
    }

    function renderShapeText(box, slide, shape, number, miniature, editing) {
        const text = document.createElement('div');
        text.className = 'shape-text';
        box.append(text);
        const placeholder = typeof shape.placeholder === 'string' && Object.hasOwn(placeholderPrompts, shape.placeholder)
            ? shape.placeholder : shape.id === -1 ? 'Title' : shape.id === -2 ? 'Body' : undefined;
        shape.paragraphs.forEach((paragraph, p) => {
            if (editing && !paragraph.readOnly) {
                const label = paragraphLabel(slide, shape, number, p, placeholder);
                const prompt = placeholder && p !== 0 ? '' : placeholderPrompts[placeholder] ?? 'Click to add text';
                text.append(editor(shape, paragraph, label, prompt));
                box.classList.add('editable');
            } else {
                const line = document.createElement('p');
                line.textContent = paragraph.text;
                layoutText(line, paragraph);
                if (miniature) previews.set(paragraph, line);
                if (editing) line.title = 'Read-only paragraph';
                text.append(line);
            }
            if (!miniature && !model.presenting) findLines.set(paragraph, text.lastElementChild);
        });
        layoutTextBox(text, shape);
        if (box.classList.contains('editable')) {
            // A virtual placeholder can become selectable without replacing its editor.
            const focusText = event => {
                if (event.type !== (objects.has(shape) ? 'dblclick' : 'click') || saveState.authoring ||
                    selection.objects.length > 1 || objectSelectionModifier(event, shape)) return;
                if (event.target === box || event.target === text) nearestField(shape, event)?.focus();
            };
            if (!objects.has(shape)) box.addEventListener('click', focusText);
            box.addEventListener('dblclick', focusText);
        }
    }

    formatTools.addEventListener('mousedown', event => {
        if (event.button === 0 && document.activeElement === fields.get(selection.paragraph) &&
            event.target.closest('button, #text-color')) event.preventDefault();
    });
    for (const button of marks) {
        button.addEventListener('click', () => applyFormat(button.id, !selectedTextFormat()?.[button.id]));
    }
    for (const button of alignments) {
        button.addEventListener('click', () => {
            applyFormat('align', button.dataset.align);
        });
    }
    if (slideAlignButton) {
        bindToolbarMenu(slideAlignButton, 'slide-text-align-menu', () => {
            const activeAlign = selectedTextFormat()?.align;
            return [
                ['left', 'Align left', 'M3 5h18M3 10h11M3 15h18M3 20h11'],
                ['center', 'Center', 'M3 5h18M6.5 10h11M3 15h18M6.5 20h11'],
                ['right', 'Align right', 'M3 5h18m-11 5h11M3 15h18m-11 5h11'],
                ['just', 'Justify', 'M3 5h18M3 10h18M3 15h18M3 20h18'],
            ].map(([value, label, path]) => ({
                label,
                icon: menuIcon(path),
                checked: activeAlign === value,
                run: () => applyFormat('align', value),
            }));
        }, 4);
    }
    textToolsButton.addEventListener('click', () => {
        if (textToolsButton.disabled) return;
        const sidePanel = window.CellBridgeSidePanel;
        if (!sidePanel) {
            textTools.hidden = !textTools.hidden;
            textToolsButton.setAttribute('aria-expanded', String(!textTools.hidden));
            return;
        }
        if (sidePanel.isOpen('slides-text-tools')) {
            sidePanel.close({ restoreFocus: true });
            return;
        }
        if (sidePanel.open({
            id: 'slides-text-tools',
            title: 'Text layout',
            content: textTools,
            onClose: () => {
                textTools.hidden = true;
                textToolsButton.setAttribute('aria-expanded', 'false');
            },
        })) {
            textToolsButton.setAttribute('aria-expanded', 'true');
        }
    });
    addTextButton.addEventListener('click', () => beginShapeText(selection.shape));

    function commitTextLayout(control) {
        if (control.disabled || !mayAuthor() || !control.reportValidity()) return;
        const key = control.dataset.box;
        const shape = selection.shape;
        const numeric = control.type === 'number';
        const value = numeric ? control.valueAsNumber : key === 'wrap' ? control.getAttribute('aria-pressed') !== 'true' : control.value;
        if (control === spacingInput) {
            const rounded = Math.round(value * 100) / 100;
            control.defaultValue = control.value = String(rounded);
            applyFormat('characterSpacing', rounded, false);
            updateDraftWarning();
        } else if (shape?.canEditTextBox === true && shape.textBox && value !== textBoxValue(shape.textBox, key)) {
            if (numeric) control.defaultValue = control.value;
            updateDraftWarning();
            void runEdit({ kind: 'textBox', shape: shape.id, textBox: { [key]: value } });
        }
    }

    for (const control of [spacingInput, ...boxControls]) {
        control.addEventListener(control.type === 'button' ? 'click' : 'change', () => commitTextLayout(control));
        if (control.type !== 'number') continue;
        if (control !== spacingInput) {
            control.min = -2147483648 / emuPerPoint;
            control.max = 2147483647 / emuPerPoint;
        }
        control.addEventListener('input', updateDraftWarning);
        control.addEventListener('blur', () => {
            updateTextTools();
            updateDraftWarning();
        });
        control.addEventListener('keydown', event => {
            if (event.isComposing || event.key !== 'Enter' && event.key !== 'Escape') return;
            event.preventDefault();
            event.stopPropagation();
            if (event.key === 'Enter') commitTextLayout(control);
            else if (control.value !== control.defaultValue) {
                control.value = control.defaultValue;
                updateDraftWarning();
            } else {
                if (window.CellBridgeSidePanel?.isOpen('slides-text-tools')) {
                    window.CellBridgeSidePanel.close({ restoreFocus: false });
                } else if (!textTools.hidden) {
                    textToolsButton.click();
                }
                (fields.get(selection.paragraph) ?? objects.get(selection.shape))?.focus({ preventScroll: true });
            }
        });
    }
    for (const button of lists) {
        button.addEventListener('click', () =>
            applyFormat('list', selection.paragraph?.format.list === button.dataset.list ? 'none' : button.dataset.list));
    }
    bindFontPicker(fontInput, 'Theme font');
    fontInput.addEventListener('change', () => applyFormat('fontFamily', fontInput.value));
    colorInput.addEventListener('change', () => applyFormat('color', colorInput.value.toUpperCase()));

    function commitSize(restoreFocus) {
        const size = sizeInput.valueAsNumber;
        // A table command can start only once the size draft has been consumed.
        if (selection.cell) showSize();
        if (editableSize(size)) applyFormat('fontSize', Math.round(size * 100) / 100, restoreFocus);
        if (!selection.cell) showSize();
    }

    sizeInput.addEventListener('change', () => commitSize(document.activeElement === sizeInput));
    sizeInput.addEventListener('input', updateDraftWarning);
    sizeInput.addEventListener('blur', updateDraftWarning);
    sizeInput.addEventListener('keydown', event => {
        if (event.key === 'Enter') commitSize(true);
        else if (event.key === 'Escape') {
            showSize();
            (fields.get(selection.paragraph) ?? selectedCellElement())?.focus({ preventScroll: true });
        } else return;
        event.preventDefault();
    });

    return { setText, selectParagraph, updateParagraphStyle, setFormat, applyFormat, beginShapeText, renderShapeText };
}
