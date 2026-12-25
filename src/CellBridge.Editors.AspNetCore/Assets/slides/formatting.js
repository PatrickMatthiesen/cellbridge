import { cellFormatReason } from './cell-range.js';
import {
    addTextButton, alignments, boxControls, byId, colorInput, fontInput, formatReason, formatTools, lists, marks,
    mixedHint, sizeInput, slideAlignButton, spacingInput, textToolsButton,
} from './dom.js';
import { sizeDraft } from './drafts.js';
import { mayAuthor } from './guards.js';
import { cellTextFormat, defaultColor, editableSize, isMixedProperty, textBoxValue } from './paragraphs.js';
import { canAddShapeText } from './shapes.js';
import { drafts, model, saveState, selection } from './state.js';
import { updateDraftWarning } from './status.js';

export function showSize() {
    const size = selectedTextFormat()?.fontSize;
    const editable = editableSize(size);
    sizeInput.value = editable ? size : '';
    if (size != null && !editable) sizeInput.title = `${size} pt is outside the editable range of 1 to 400 pt.`;
    else sizeInput.removeAttribute('title');
    drafts.displayedSize = sizeInput.value;
    updateDraftWarning();
}

export function selectedTextFormat() {
    return selection.paragraph?.format ?? (selection.cell && cellTextFormat(selection.shape, selection.cell));
}

export function updateTextTools() {
    const shape = selection.shape;
    const editable = mayAuthor();
    const box = shape?.canEditTextBox === true && shape.textBox;
    const paragraph = selection.paragraph || selection.cell && !cellFormatReason();
    addTextButton.hidden = !canAddShapeText(shape);
    addTextButton.disabled = !editable || addTextButton.hidden;
    textToolsButton.disabled = !editable || !box && !paragraph;
    byId('paragraph-layout').hidden = !selection.paragraph && !selection.cell;
    spacingInput.disabled = !editable || !paragraph;
    if (document.activeElement !== spacingInput) {
        const mixed = selection.paragraph && isMixedProperty(selection.paragraph, 'characterSpacing') &&
            !selection.paragraph.forceFormat.has('characterSpacing');
        spacingInput.defaultValue = spacingInput.value = mixed ? '' : selectedTextFormat()?.characterSpacing ?? '';
        spacingInput.placeholder = mixed ? 'Mixed' : '–';
    }
    byId('text-box-layout').hidden = !box;
    for (const control of boxControls) {
        control.disabled = !editable || !box;
        if (!box || document.activeElement === control) continue;
        const value = textBoxValue(box, control.dataset.box);
        if (control.dataset.box === 'wrap') control.setAttribute('aria-pressed', value);
        else if (control.type === 'number') control.defaultValue = control.value = value ?? '';
        else control.value = value;
    }
}

export function updateFormatControls(resetSize = false) {
    const cellReason = selection.cell && cellFormatReason();
    const format = model.canEdit && !model.presenting && !saveState.authoring && !cellReason ? selectedTextFormat() : undefined;
    const reason = format ? '' : !model.canEdit ? 'Presentation is read-only.' :
        cellReason || 'Select an editable paragraph or table cell.';
    if (formatReason.textContent !== reason) {
        formatReason.textContent = reason;
        formatTools.title = reason;
    }
    sizeInput.disabled = colorInput.disabled = fontInput.disabled = !format;
    byId('font-family-button').disabled = !format || !window.CellBridgeMenu;
    const family = format && selection.paragraph && isMixedProperty(selection.paragraph, 'fontFamily') &&
        !selection.paragraph.forceFormat.has('fontFamily') ? 'mixed' : format?.fontFamily ?? '';
    const imported = fontInput.querySelector('[data-imported]');
    if (imported && imported.value !== family) imported.remove();
    if (family && !Array.from(fontInput.options).some(option => option.value === family)) {
        const option = new Option(family, family);
        option.dataset.imported = '';
        fontInput.append(option);
    }
    fontInput.value = family;
    fontInput.title = format ? 'Font family: ' + fontInput.selectedOptions[0].textContent : 'Font family';
    if (resetSize || !sizeDraft()) showSize();
    colorInput.value = format?.color.slice(0, 7) ?? defaultColor;
    colorInput.parentElement.style.setProperty('--text-color', colorInput.value);
    const hint = selection.paragraph?.mixed ? 'Mixed formatting' : '';
    if (mixedHint.textContent !== hint) mixedHint.textContent = hint;
    for (const button of lists) {
        button.disabled = !format || !selection.paragraph;
        button.setAttribute('aria-pressed', String(format?.list === button.dataset.list));
    }
    for (const button of [...marks, ...alignments]) {
        button.disabled = !format;
        const mixed = format && selection.paragraph && isMixedProperty(selection.paragraph, button.id) &&
            !selection.paragraph.forceFormat.has(button.id);
        button.setAttribute('aria-pressed', mixed ? 'mixed' : button.dataset.align ? format?.align === button.dataset.align :
            Boolean(format?.[button.id]));
    }
    if (slideAlignButton) {
        slideAlignButton.disabled = !format;
        const alignPaths = {
            left: 'M3 5h18M3 10h11M3 15h18M3 20h11',
            center: 'M3 5h18M6.5 10h11M3 15h18M6.5 20h11',
            right: 'M3 5h18m-11 5h11M3 15h18m-11 5h11',
            just: 'M3 5h18M3 10h18M3 15h18M3 20h18',
        };
        const current = alignPaths[format?.align] ? format.align : 'left';
        const path = slideAlignButton.querySelector('svg path');
        if (path) path.setAttribute('d', alignPaths[current]);
    }
    updateTextTools();
}
