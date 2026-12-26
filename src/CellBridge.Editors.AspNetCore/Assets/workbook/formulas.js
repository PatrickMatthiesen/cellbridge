import { canEditHeader, worksheetDialogOpen } from './actions.js';
import { address, parseAddress, rangeLabel } from './addresses.js';
import { record } from './cells.js';
import { updateControls, updateValueBar } from './controls.js';
import { draftEntry, editChanged, editWorksheet, setNotice } from './draft.js';
import { editor, element, functionButton, grid, sheetPicker, showFormulaBar, tabs, valueBar } from './elements.js';
import { entryAt, rangeIndexContains, readOnlyCell, validationAt, validationInputMode } from './entries.js';
import { refreshFilter } from './filter-view.js';
import { activeBox, bounds, frozenColumns, frozenRows, hasVisibleSelection, placeBox } from './geometry.js';
import { cellLengthLimit } from './limits.js';
import { paintRowLabels, renderedRows } from './paint.js';
import { positionReferences, reveal } from './render.js';
import { select } from './selection.js';
import { formulaHelp, session } from './session.js';
import { authoring, cursor, inputState, model, transfer } from './state.js';

let commands;

function acceptsFormula(worksheet, cellAddress) {
    return worksheet && !authoring.applying && !worksheetDialogOpen() && !readOnlyCell(worksheet, cellAddress) &&
        !validationAt(worksheet, cellAddress) && !rangeIndexContains(worksheet.tableInputRows, cellAddress);
}

export function canPickReference() {
    return formulaHelp && inputState.edit?.formula && !inputState.edit.composing && inputState.edit.value.length <= cellLengthLimit &&
        acceptsFormula(editWorksheet(), inputState.edit.address);
}

export function functionTarget() {
    if (!model.sheet || inputState.edit?.composing || !inputState.edit && !hasVisibleSelection()) return;
    const worksheet = inputState.edit ? editWorksheet() : model.sheet;
    if (!worksheet) return;
    const cellAddress = inputState.edit?.address ?? address(cursor.active);
    const { value, formula, numeric } = inputState.edit ? draftEntry() : entryAt(worksheet, cellAddress);
    return {
        value: inputState.edit?.value ?? value, formula, numeric, input: inputState.edit?.input,
        date1904: worksheet.date1904, editable: acceptsFormula(worksheet, cellAddress)
    };
}

export function insertFunction(value, caret) {
    if (!inputState.edit && !beginEdit(valueBar)) return;
    const { input } = inputState.edit;
    input.focus({ preventScroll: true });
    inputState.edit.atStart = true;
    input.setRangeText(value, 0, input.value.length, 'end');
    input.setSelectionRange(caret, caret);
    input.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertReplacementText' }));
}

export function formulaOperand() {
    if (!canPickReference()) return;
    const { input, referencePick } = inputState.edit;
    if (referencePick?.end === input.selectionStart && input.selectionStart === input.selectionEnd) return referencePick;
    return formulaHelp.operand(input, inputState.edit.sheet);
}

export function isFormulaSheetControl(target) {
    return Boolean(target && (target === sheetPicker || tabs.contains(target)) && formulaOperand());
}

export function updateFormulaHelp() {
    if (!formulaHelp) return;
    grid.toggleAttribute('data-picking-reference', Boolean(formulaOperand()));
    if (canPickReference() && inputState.edit.input === inputState.edit.input.ownerDocument.activeElement) {
        formulaHelp.update(inputState.edit.input, model.sheet.name, inputState.edit.sheet);
        if (frozenRows || frozenColumns) positionReferences();
    } else {
        formulaHelp.clear();
    }
}

export function beginEdit(input, replacement) {
    if (authoring.applying || !hasVisibleSelection()) return false;
    const cellAddress = address(cursor.active);
    const header = canEditHeader(cellAddress);
    if (!header && readOnlyCell(model.sheet, cellAddress)) return false;
    transfer.pasteTextTarget = undefined;
    const original = { ...entryAt(model.sheet, cellAddress) };
    original.value = original.value.replace(/\r\n?/g, '\n');
    const value = replacement ?? original.value;
    const formula = !header && (replacement === undefined ? original.formula : value.startsWith('='));
    inputState.edit = { input, original, sheet: model.sheet.name, address: cellAddress, value, formula, header, interpret: replacement !== undefined,
        textPrefix: replacement?.startsWith("'") };
    paintRowLabels(renderedRows.get(cursor.active.row));
    input.value = value;
    if (input === editor) {
        reveal(cursor.active);
        placeBox(editor, activeBox());
        editor.inputMode = validationInputMode(validationAt(model.sheet, cellAddress));
        editor.setAttribute('aria-label', (header ? 'Rename table header ' : 'Edit ') + cellAddress);
        editor.hidden = false;
        editor.focus({ preventScroll: true });
        editor.setSelectionRange(editor.value.length, editor.value.length);
    }
    setNotice();
    updateValueBar();
    updateControls();
    updateFormulaHelp();
    if (editChanged()) session.changed();
    return true;
}

export async function renameHeader(draft, attempt, afterRename) {
    const { address: range, sheet, input, value } = draft;
    const name = value.trim();
    if (!name || name.length > 255 || /[\p{Cc}]|_x[\da-f]{4}_/iu.test(name)) {
        setNotice('Enter a unique table header of 1 to 255 characters without control characters.');
        input.focus({ preventScroll: true });
        return false;
    }
    if (!canEditHeader(range)) {
        setNotice('Copy your header and review the table before renaming it.');
        return false;
    }
    // Only ordinary edits belong in the preliminary cell save. Keep the header
    // draft separate until the version-checked table change succeeds.
    inputState.edit = null;
    editor.hidden = true;
    const saved = await commands.runStructure({ kind: 'renameTableHeader', sheet, range, name }, { attempt, headerDraft: draft });
    if (saved) {
        if (address(cursor.active) === range) afterRename?.();
        return true;
    }
    select(parseAddress(range));
    inputState.edit = draft;
    input.value = value;
    paintRowLabels(renderedRows.get(cursor.active.row));
    if (input === editor) {
        placeBox(editor, activeBox());
        editor.hidden = false;
    }
    updateValueBar();
    updateControls();
    input.focus({ preventScroll: true });
    session.changed();
    return false;
}

export function finishEdit(cancel = false, afterRename) {
    if (!inputState.edit) return true;
    formulaHelp?.closePanel();
    if (inputState.edit.composing && !cancel) return false;
    inputState.referenceDrag = undefined;
    const { address: cellAddress } = inputState.edit;
    if (inputState.edit.sheet !== model.sheet.name && !commands.switchToSheet(inputState.edit.sheet, inputState.edit.originView)) return false;
    inputState.edit.originView = undefined;
    if (!cancel && editChanged()) {
        const entry = draftEntry();
        if (inputState.edit.header) {
            void renameHeader(inputState.edit, undefined, afterRename);
            return false;
        }
        if (entry.value.length > cellLengthLimit) {
            setNotice('A cell can contain up to 32,767 characters.');
            return false;
        }
        if (!record([{ address: cellAddress, entry }])) return false;
    }
    inputState.edit = null;
    refreshFilter();
    paintRowLabels(renderedRows.get(parseAddress(cellAddress).row));
    updateFormulaHelp();
    editor.hidden = true;
    setNotice();
    updateValueBar();
    updateControls();
    session.changed();
    return true;
}

// A filter can move the selection as soon as the edited row stops matching.
// Never redirect a command intended for that row to its neighbor or the header.
export function finishSelectionEdit() {
    const target = cursor.filterView && inputState.edit && rangeLabel(bounds());
    if (!finishEdit()) return false;
    if (target && (!hasVisibleSelection() || target !== rangeLabel(bounds()))) {
        setNotice('The edited row no longer matches the filter. Select a visible cell and try again.');
        grid.focus({ preventScroll: true });
        return false;
    }
    return true;
}

export function writePickedReference(pick, position) {
    if (!inputState.edit || inputState.edit !== pick.edit) return;
    const first = pick.endpointSheet ? position : pick.position;
    const start = address({ row: Math.min(first.row, position.row), column: Math.min(first.column, position.column) });
    const end = address({ row: Math.max(first.row, position.row), column: Math.max(first.column, position.column) });
    const qualifier = pick.endpointSheet || inputState.edit.sheet === model.sheet.name
        ? '' : "'" + model.sheet.name.replaceAll("'", "''") + "'!";
    const text = qualifier + start + (start === end ? '' : ':' + end);
    if (pick.text === text) return;
    const input = inputState.edit.input;
    if (input.value.length - (pick.end - pick.start) + text.length > cellLengthLimit) {
        setNotice('A cell can contain up to 32,767 characters.');
        return;
    }
    input.focus({ preventScroll: true });
    formulaHelp.replace(input, text, pick);
    pick.text = text;
    pick.end = pick.start + text.length;
    inputState.edit.referencePick = { start: pick.start, end: pick.end, endpointSheet: pick.endpointSheet };
    updateFormulaHelp();
}

export function startReferencePick(event, position, pointerId) {
    if (event.button !== 0 || !position || event.ctrlKey || event.metaKey || event.altKey || event.shiftKey) return false;
    const operand = formulaOperand();
    if (!operand) return false;
    event.preventDefault();
    formulaHelp.closePanel();
    inputState.referenceClick = event.type !== 'click';
    if (operand.endpointSheet && operand.endpointSheet.toUpperCase() !== model.sheet.name.toUpperCase()) {
        setNotice('Pick the end of the range on ' + operand.endpointSheet + '.');
        return true;
    }
    const pick = { ...operand, position, edit: inputState.edit, pointerId };
    if (event.type !== 'click') inputState.referenceDrag = pick;
    writePickedReference(pick, position);
    return true;
}

const expandFormula = element('expand-formula');

export function showFunctionPanel(event) {
    if (event.key !== 'F3' || !event.shiftKey || event.ctrlKey || event.altKey || event.metaKey ||
        event.isComposing || functionButton.disabled) return false;
    event.preventDefault();
    if (!event.repeat) {
        showFormulaBar();
        formulaHelp.togglePanel(true);
    }
    return true;
}

export function bindFormulaEditor(handlers) {
    commands = handlers;
    // The function catalog lives in the formula bar. A ribbon invocation
    // must reveal its controls before the catalog computes its position.
    functionButton.addEventListener('click', showFormulaBar, { capture: true });
    expandFormula.addEventListener('click', () => {
        showFormulaBar();
        const expanded = expandFormula.getAttribute('aria-expanded') === 'true';
        expandFormula.setAttribute('aria-expanded', !expanded);
        expandFormula.title = expanded ? 'Expand formula bar' : 'Collapse formula bar';
        expandFormula.setAttribute('aria-label', expandFormula.title);
        if (model.sheet) reveal(cursor.active);
    });
}
