import { submittedUndoCell } from './actions.js';
import { address } from './addresses.js';
import { renderPendingResults, resetPendingCalculation } from './calculation.js';
import { togglePendingSort, trimStructureHistory } from './cells.js';
import { updateControls, updateValueBar } from './controls.js';
import { updateCalculationStatus } from './display.js';
import { editChanged, setNotice, updateNotice } from './draft.js';
import { sortDialog, structureOpen } from './elements.js';
import { structureSurface } from './structure-surface.js';
import {
    containsValidation, formatDifference, hasFormulaOutput, isBlankEntry, originalEntry, originalFormat,
    rangeHasMerges, rangeIndexContains, readOnlyCell, sameValue, validationAcceptsEntry, validationAt
} from './entries.js';
import { finishEdit, renameHeader } from './formulas.js';
import { savedSizes } from './geometry.js';
import { indexWorkbook } from './index-workbook.js';
import { requestLimitMessage, sortMergeScanLimit } from './limits.js';
import { readWorkbook, showWorkbook } from './load.js';
import {
    acknowledgeFormats, cellChanges, changesAfterSave, dimensionsAfterSave, fitsSaveRequest
} from './requests.js';
import { session } from './session.js';
import { authoring, edits, inputState, model, pendingSorts, recovery, redo, submission, undo } from './state.js';

function mergeTargetMatches(original, fresh, cellAddress) {
    if (original.date1904 !== fresh.date1904 || readOnlyCell(original, cellAddress) || readOnlyCell(fresh, cellAddress)) return false;
    if (rangeIndexContains(original.tableInputRows, cellAddress) !== rangeIndexContains(fresh.tableInputRows, cellAddress)) return false;
    if (JSON.stringify(validationAt(original, cellAddress)) !== JSON.stringify(validationAt(fresh, cellAddress))) return false;
    const before = original.cells.get(cellAddress);
    const after = fresh.cells.get(cellAddress);
    if (Boolean(before) !== Boolean(after) || formatDifference(
        originalFormat(original, cellAddress, before), originalFormat(fresh, cellAddress, after))) return false;
    if (!before) return true;
    if (before.rawType !== after.rawType) return false;
    // A recalculated result can differ even when the cell's formula is unchanged.
    if (before.rawType === 'formula') return Boolean(before.formula) && before.formula === after.formula;
    return ['blank', 'string', 'number'].includes(before.rawType) &&
        before.formula === null && after.formula === null && before.value === after.value;
}

function sameMergeWorkbook(fresh) {
    return fresh?.canEdit && fresh.mergeScope === model.workbook.mergeScope && fresh.version.trim() &&
        fresh.version !== model.workbook.version && fresh.csrfToken.trim() &&
        fresh.sheets.length === model.workbook.sheets.length &&
        fresh.sheets.every((worksheet, index) => worksheet.name === model.workbook.sheets[index].name);
}

function sortNeighborMatches(original, fresh, cellAddress) {
    const after = fresh.cells.get(cellAddress);
    const before = original.cells.get(cellAddress);
    const formulaOutput = hasFormulaOutput(after);
    if (!formulaOutput && isBlankEntry(originalEntry(fresh, cellAddress))) return true;
    return formulaOutput === hasFormulaOutput(before) &&
        sameValue(originalEntry(original, cellAddress), originalEntry(fresh, cellAddress));
}

function sortRangeMatches(original, fresh, range) {
    const { top, bottom, left, right, checkLeft, checkRight } = range;
    if (containsValidation(range, fresh) || rangeHasMerges(fresh, range)) return false;
    for (let column = left; column <= right; column++) {
        if ((fresh.layout?.columnWidths?.[column + 1] ?? fresh.layout?.defaultColumnWidth) === 0) return false;
    }
    for (let row = top; row <= bottom; row++) {
        if ((fresh.layout?.rowHeights?.[row + 1] ?? fresh.layout?.defaultRowHeight) === 0) return false;
        if (checkLeft && !sortNeighborMatches(original, fresh, address({ row, column: left - 1 }))) return false;
        if (checkRight && !sortNeighborMatches(original, fresh, address({ row, column: right + 1 }))) return false;
        for (let column = left; column <= right; column++) {
            const cellAddress = address({ row, column });
            if (!mergeTargetMatches(original, fresh, cellAddress) ||
                hasFormulaOutput(original.cells.get(cellAddress)) !== hasFormulaOutput(fresh.cells.get(cellAddress))) return false;
        }
    }
    return true;
}

function prepareMerge(fresh) {
    if (!sameMergeWorkbook(fresh)) return false;

    const originals = new Map(model.workbook.sheets.map(worksheet => [worksheet.name, worksheet]));
    const refreshed = new Map(fresh.sheets.map(worksheet => [worksheet.name, worksheet]));
    function sameDimension({ sheet, axis, index }) {
        const original = originals.get(sheet);
        const latest = refreshed.get(sheet);
        return original && latest && !latest.readOnly &&
            savedSizes(original, axis)?.[index] === savedSizes(latest, axis)?.[index];
    }
    for (const sizes of [submission.dimensions, edits.dimensions]) {
        for (const change of sizes.values()) if (!sameDimension(change)) return false;
    }
    const targetMatches = (name, cellAddress) => mergeTargetMatches(originals.get(name), refreshed.get(name), cellAddress);
    const checkedSortRanges = new Map();
    let sortCellsRemaining = sortMergeScanLimit;
    function sortMatches(sortRange) {
        if (!sortRange) return true;
        const { sheet, top, bottom, left, right, checkLeft, checkRight } = sortRange;
        const key = JSON.stringify([sheet, top, bottom, left, right, checkLeft, checkRight]);
        if (!checkedSortRanges.has(key)) {
            // Check active sorts first. Treat unverified history as unsafe if we reach the scan limit.
            sortCellsRemaining -= (bottom - top + 1) * (right - left + 1 + Number(checkLeft) + Number(checkRight));
            checkedSortRanges.set(key, sortCellsRemaining >= 0 &&
                sortRangeMatches(originals.get(sheet), refreshed.get(sheet), sortRange));
        }
        return checkedSortRanges.get(key);
    }
    // Edits made during the request will be carried forward to the fresh view, including an open draft.
    for (const changedSheets of [submission.changes, edits.pending]) {
        for (const [name, cells] of changedSheets) {
            if ([...cells.keys()].some(cellAddress => !targetMatches(name, cellAddress))) return false;
        }
    }
    for (const sorts of [submission.sorts, pendingSorts]) {
        for (const sortRange of sorts) {
            if (!sortMatches(sortRange)) return false;
        }
    }
    if (inputState.edit && !targetMatches(inputState.edit.sheet, inputState.edit.address)) return false;
    if (!fitsSaveRequest(edits.pending, fresh)) return false;

    // Keep only transactions that can still be applied in order without restoring an older server value.
    for (const history of [undo, redo]) {
        const lastUnsafe = history.findLastIndex(transaction =>
            transaction.restore || !sortMatches(transaction.sortRange) ||
            transaction.resized?.some(change => !sameDimension({ ...change, sheet: transaction.sheet })) ||
            transaction.changes.some(change => !targetMatches(transaction.sheet, change.address)));
        if (lastUnsafe >= 0) history.splice(0, lastUnsafe + 1);
    }
    return true;
}

function postChanges(attempt, base, changes) {
    if (!fitsSaveRequest(changes, base, undefined, submission.dimensions)) throw new Error(requestLimitMessage);
    return attempt.post(async () => indexWorkbook(await model.client.save(base.version, cellChanges(changes, base), base.csrfToken,
        base.history ?? undefined, submission.dimensions.size ? [...submission.dimensions.values()] : undefined)));
}

function snapshotPendingChanges() {
    submission.changes = edits.pending;
    submission.dimensions = edits.dimensions;
    submission.sorts = new Set(pendingSorts);
    submission.validationChanges = new Map();
    for (const [name, cells] of submission.changes) {
        const worksheet = model.workbook.sheets.find(sheet => sheet.name === name);
        for (const [address, entry] of cells) {
            const validation = validationAt(worksheet, address);
            if (!validation) continue;
            const original = originalEntry(worksheet, address);
            if (sameValue(original, entry) || validationAcceptsEntry(validation, original)) continue;
            if (!submission.validationChanges.has(name)) submission.validationChanges.set(name, new Map());
            submission.validationChanges.get(name).set(address, original);
        }
    }
}

async function saveWithReconciliation(attempt) {
    try {
        return await postChanges(attempt, model.workbook, submission.changes);
    } catch (error) {
        if (error.status !== 409) throw error;
        if (resetPendingCalculation({ discardDisplayResults: true })) renderPendingResults();
        submission.validationChanges = undefined;
        updateControls();
        updateNotice();
        if (structureOpen() || authoring.applying) authoring.stale = true;
        attempt.checkSavePermission();
        if (typeof model.workbook.mergeScope !== 'string' || !model.workbook.mergeScope.trim()) throw error;

        const fresh = await readWorkbook().catch(() => null);
        attempt.checkSavePermission();
        if (!prepareMerge(fresh)) {
            if (sameMergeWorkbook(fresh)) recovery.sheets = fresh.sheets;
            submission.conflictRequiresReload = true;
            throw error;
        }
        // Edits made during the retry must start from the server values we just checked.
        showWorkbook(fresh);
        // The first batch was rejected. Take a new snapshot so the retry includes newer edits and undos.
        snapshotPendingChanges();
        updateControls();
        updateNotice();
    }

    if (!submission.changes.size && !submission.dimensions.size) return model.workbook;
    try {
        return await postChanges(attempt, model.workbook, submission.changes);
    } catch (error) {
        if (error.status === 409) submission.conflictRequiresReload = true;
        throw error;
    }
}

export async function save(automatic, attempt) {
    if (submission.changes || authoring.posting || submission.conflictRequiresReload || !model.workbook?.canEdit ||
        (automatic && (inputState.edit || submission.error || structureOpen() || sortDialog.open))) return false;
    if (inputState.edit?.header && editChanged()) return !inputState.edit.composing && renameHeader(inputState.edit, attempt);
    if (!finishEdit()) return false;
    return saveCells(automatic, attempt);
}

export async function saveCells(automatic, attempt) {
    if (edits.calculation?.rejected) {
        setNotice();
        return false;
    }
    if (!edits.pending.size && !edits.dimensions.size) return;
    snapshotPendingChanges();
    recovery.sheets = undefined;
    // Keep a finished preview visible until the save returns. Replacing the
    // workbook or making another edit invalidates it.
    if (edits.calculation && !edits.calculation.sheets) resetPendingCalculation();
    updateCalculationStatus();
    submission.error = '';
    setNotice();
    updateControls();
    let saveFailure;
    try {
        const original = model.workbook;
        const data = await saveWithReconciliation(attempt);
        const reconciled = model.workbook !== original;
        if (data.historyReset || (model.workbook.history && !data.history)) trimStructureHistory();
        edits.pending = changesAfterSave(edits.pending, data);
        edits.dimensions = dimensionsAfterSave(edits.dimensions);
        // Rebase the sort history changes made while this snapshot was saving.
        for (const sortRange of submission.sorts) togglePendingSort(sortRange);
        acknowledgeFormats(data);
        if (submission.validationChanges?.size) {
            const lastRestricted = undo.findLastIndex(submittedUndoCell);
            if (lastRestricted >= 0) {
                // Older transactions cannot be reached without reversing this one first.
                undo.splice(0, lastRestricted + 1);
                submission.notice = 'Undo history was shortened because a saved edit replaced a value that fails cell validation.';
            }
        }
        submission.automatic = automatic;
        if (data !== model.workbook) showWorkbook(data, { ownCellSave: !reconciled && !submission.sorts.size });
        session.setRecoveryNeeded(Boolean(recovery.command), structureOpen() ? structureSurface().container : undefined);
        // End the flush if the user started another draft while this revision was saving.
        if (editChanged()) return false;
    } catch (error) {
        saveFailure = error;
        // An explicit save can beat the preview. Only flag the formula the
        // server actually saw, not a correction made while it was saving.
        if (error.status === 422 && error.address && submission.changes.get(error.sheet)?.get(error.address)?.formula)
            return false;
        if (session.recoveryMessage) recovery.uncertainCells = submission.changes;
        if (!session.isSaveUnavailable(error)) session.setRecoveryNeeded(true);
        if (!session.isSaveUnavailable(error) && !session.recoveryMessage) {
            submission.error = error.message + (error.status === 409 ? ' Copy your changes before reloading.' : ' Your changes are still here.');
        }
        return false;
    } finally {
        const rejected = saveFailure?.status === 422 && submission.changes.get(saveFailure.sheet)?.get(saveFailure.address);
        submission.changes = undefined;
        submission.dimensions = undefined;
        submission.sorts = undefined;
        // An unconfirmed write can still have replaced the invalid original.
        if (!session.recoveryMessage) submission.validationChanges = undefined;
        if (!edits.pending.size) pendingSorts.clear();
        const previousCalculation = edits.calculation;
        if (previousCalculation && (!previousCalculation.sheets || submission.conflictRequiresReload) &&
            resetPendingCalculation({ discardDisplayResults: Boolean(saveFailure && !rejected?.formula), skipPreview: saveFailure?.status === 409 })) {
            renderPendingResults();
        }
        if (edits.calculation && rejected?.formula &&
            edits.pending.get(saveFailure.sheet)?.get(saveFailure.address)?.value === rejected.value)
            edits.calculation.rejected = { sheet: saveFailure.sheet, address: saveFailure.address, value: rejected.value };
        updateValueBar();
        updateControls();
        updateNotice();
    }
}
