import { address, parseAddress } from './addresses.js';
import { resetPendingCalculation } from './calculation.js';
import { renderCharts } from './charts.js';
import { updateControls, updateValueBar } from './controls.js';
import { setNotice, updateNotice } from './draft.js';
import { cellChoices, grid } from './elements.js';
import {
    cannotWriteNumber, entryAt, formatDifference, inputIsNumber, numberPrecisionMessage, originalEntry,
    rangeIndexContains, readOnlyCell, sameEntry, sameValue, validationAcceptsEntry, validationAt,
    validationInstruction
} from './entries.js';
import { refreshFilter } from './filter-view.js';
import { indexMatches } from './find-index.js';
import { hasVisibleSelection, positionVisible } from './geometry.js';
import { changeLimit, requestLimitMessage } from './limits.js';
import { refreshVisibleCells } from './paint.js';
import { changesAfterSave, dimensionsAfterSave, fitsSaveRequest } from './requests.js';
import { session } from './session.js';
import { authoring, cursor, edits, inputState, model, pendingSorts, redo, submission, undo } from './state.js';

export function applyChanges(worksheet, values, undoing = false) {
    const modified = new Map(edits.pending.get(worksheet.name));
    for (const { address: cellAddress, entry } of values) {
        if (readOnlyCell(worksheet, cellAddress)) {
            setNotice('Cell ' + cellAddress + ' is read-only. The edit could not be applied.');
            return false;
        }
        const previous = entryAt(worksheet, cellAddress);
        if (!sameValue(entry, previous) && (cannotWriteNumber(entry) || cannotWriteNumber(previous))) {
            setNotice(numberPrecisionMessage(cellAddress));
            return false;
        }
        const original = originalEntry(worksheet, cellAddress);
        const validation = validationAt(worksheet, cellAddress);
        if (validation) {
            // This Undo removes a pending value. It never writes the invalid original.
            const cancelsLocalValue = undoing && sameEntry(entry, original) &&
                !submission.validationChanges?.get(worksheet.name)?.has(cellAddress);
            if ((!cancelsLocalValue && !validationAcceptsEntry(validation, entry)) ||
                formatDifference(previous.format, entry.format)) {
                setNotice(cellAddress + ': ' + (validation.error ?? validationInstruction(validation)));
                return false;
            }
        }
        if (entry.formula && /^=[ \t\r\n]*IFERROR[ \t\r\n]*\([ \t\r\n]*__xludf\.DUMMYFUNCTION[ \t\r\n]*\(/i.test(entry.value)) {
            setNotice(cellAddress + ': Fixed imported results are read-only.');
            return false;
        }
        if (entry.formula && !sameValue(entry, original) && rangeIndexContains(worksheet.tableInputRows, cellAddress)) {
            setNotice(cellAddress + ': Enter a value. To calculate a whole column, use Set calculated column formula in Table tools.');
            return false;
        }
        if (sameEntry(entry, original)) modified.delete(cellAddress);
        else modified.set(cellAddress, entry);
    }
    const next = new Map(edits.pending);
    if (modified.size) next.set(worksheet.name, modified);
    else next.delete(worksheet.name);
    if (!fitsSaveRequest(next) || (submission.changes &&
        !fitsSaveRequest(changesAfterSave(next), model.workbook, submission.changes, dimensionsAfterSave(edits.dimensions)))) {
        setNotice(requestLimitMessage);
        return false;
    }
    const valuesChanged = values.some(({ address, entry }) => !sameValue(entry, entryAt(worksheet, address)));
    edits.pending = next;
    const addresses = new Set(values.map(change => change.address));
    const calculationChanged = valuesChanged && resetPendingCalculation();
    // Paste and fill establish their new selection before moving any rows.
    if (cursor.filterView && !inputState.edit) queueMicrotask(refreshFilter);
    if (calculationChanged) renderCharts();
    if (!edits.pending.size && !edits.dimensions.size && !submission.conflictRequiresReload) submission.error = '';
    indexMatches();
    refreshVisibleCells(addresses, calculationChanged);
    updateValueBar();
    return true;
}

export function togglePendingSort(sortRange) {
    if (!pendingSorts.delete(sortRange)) pendingSorts.add(sortRange);
}

export function trackHistoryChange({ sortRange }) {
    // Applying and reversing a sort cancel relative to the same workbook revision.
    if (sortRange) togglePendingSort(sortRange);
    if (!edits.pending.size && !submission.changes) pendingSorts.clear();
}

export function record(values, sortRange) {
    if (authoring.applying || (!inputState.edit && !hasVisibleSelection())) return false;
    const changes = [];
    for (const change of values) {
        if (!change) return false;
        if (cursor.filterView && !positionVisible(parseAddress(change.address))) {
            setNotice('Clear the filter view before changing hidden cells.');
            return false;
        }
        const previous = entryAt(model.sheet, change.address);
        const entry = { ...change.entry, format: change.entry.format ?? previous.format };
        entry.numeric ??= !entry.formula && inputIsNumber(model.sheet, change.address, entry.value);
        if (sameEntry(previous, entry)) continue;
        changes.push({ address: change.address, previous, entry });
        // A transaction can revert an entire pending batch and create a new batch.
        if (changes.length > 2 * changeLimit) {
            setNotice(requestLimitMessage);
            return false;
        }
    }
    if (!changes.length) return true;
    if (!applyChanges(model.sheet, changes)) return false;
    const transaction = { sheet: model.sheet.name, changes, sortRange };
    trackHistoryChange(transaction);
    undo.push(transaction);
    redo.length = 0;
    updateNotice();
    updateControls();
    if (!inputState.edit) session.changed();
    return true;
}

export function trimStructureHistory() {
    for (const stack of [undo, redo]) {
        const last = stack.findLastIndex(item => item.restore);
        if (last >= 0) stack.splice(0, last + 1);
    }
}

export function bindCellChoices() {
    cellChoices.addEventListener('change', () => {
        setNotice();
        if (!record([{ address: address(cursor.active), entry: { value: cellChoices.value, formula: false } }])) updateValueBar();
        grid.focus({ preventScroll: true });
    });
}
