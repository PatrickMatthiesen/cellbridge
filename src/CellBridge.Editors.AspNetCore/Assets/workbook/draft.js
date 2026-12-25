import { submittedUndoCell } from './actions.js';
import { dateEntry } from './display.js';
import { element, fixFormula, retry } from './elements.js';
import { inputIsNumber, readOnlySheet, sameValue, validationAt } from './entries.js';
import { dateSerial, storedNumberPattern } from './format.js';
import { session } from './session.js';
import { authoring, edits, inputState, model, submission, undo } from './state.js';

const status = element('save-status');

export function updateNotice() {
    const blockedCell = submittedUndoCell(undo.at(-1));
    const invalid = edits.calculation?.rejected;
    const issue = invalid && window.CellBridgeWorkbookFormulas?.syntaxIssue?.(invalid.value);
    const guidance = invalid && ('Can’t save yet. ' + invalid.sheet + '!' + invalid.address + ' ' +
        (issue || 'has an invalid or unsupported formula') + '. Your edits are still in this tab.');
    const message = session.recoveryMessage || submission.notice || guidance || submission.error ||
        (blockedCell ? 'Undo for ' + blockedCell + ' is unavailable while its edit is saving.' : '');
    element('notice').hidden = !message;
    element('notice').toggleAttribute('data-error', Boolean(session.recoveryMessage || guidance || submission.error));
    const text = element('notice-text');
    if (text.textContent !== message) text.textContent = message;
    retry.hidden = !model.loadFailed;
    fixFormula.hidden = !invalid || message !== guidance;
    if (invalid) fixFormula.textContent = 'Edit ' + invalid.address;
}

export function setNotice(message = '') {
    submission.notice = message;
    updateNotice();
}

export function editChanged() {
    return Boolean(inputState.edit && !sameValue(draftEntry(), inputState.edit.original));
}

export function dirty() {
    return Boolean(submission.changes) || authoring.posting || edits.pending.size > 0 || edits.dimensions.size > 0 || editChanged();
}

export function updateSaveStatus(changed = dirty()) {
    const [state, label] = submission.changes || authoring.posting ? ['saving', 'Saving…']
        : model.loadFailed ? ['error', 'Load failed']
        : !model.workbook ? ['loading', 'Loading workbook…']
        : session.recoveryMessage || submission.conflictRequiresReload ? ['error', 'Reload required']
        : session.saveBlock && (model.workbook.canEdit || changed) ? ['error', 'Save blocked']
        : !model.workbook.canEdit ? ['read-only', 'View only']
        : edits.calculation?.rejected ? ['error', 'Fix formula']
        : submission.error && changed ? ['error', 'Save failed']
        : changed ? ['unsaved', 'Unsaved changes']
        : session.draftDirty && !authoring.applying ? ['dirty', 'Draft']
        : readOnlySheet(model.sheet) ? ['read-only', 'View only']
        : ['saved', submission.automatic ? 'Autosaved' : 'Saved'];
    if (status.dataset.state !== state || status.textContent !== label) {
        status.dataset.state = state;
        status.textContent = label;
    }
}

export function editWorksheet() {
    return model.workbook.sheets.find(worksheet => worksheet.name === inputState.edit?.sheet);
}

export function draftEntry() {
    const { address: cellAddress, value, formula, original, interpret, textPrefix } = inputState.edit;
    if (!interpret) return original;
    if (inputState.edit.header) return { value, formula: false, numeric: false };
    const worksheet = editWorksheet();
    if (!formula && textPrefix && (storedNumberPattern.test(value.slice(1)) ||
        dateSerial(value.slice(1), worksheet?.date1904) != null))
        return { value: value.slice(1), formula: false, numeric: false, literalType: 'string' };
    if (!formula && worksheet && ['general', 'date'].includes(original.format.numberFormat) &&
        !validationAt(worksheet, cellAddress)) {
        const date = dateEntry(value, original.format, worksheet, cellAddress);
        if (date) return date;
    }
    return { value, formula, numeric: !formula && Boolean(worksheet && inputIsNumber(worksheet, cellAddress, value)) };
}

export function reportSkipped(skipped) {
    setNotice(skipped ? 'Skipped ' + skipped + (skipped === 1 ? ' read-only cell.' : ' read-only cells.') : '');
}
