import { address, columnCount, columnName, gridBounds, rangeLabel } from './addresses.js';
import { filterDialog, grid, inspector, mac, sortDialog, structureOpen } from './elements.js';
import {
    containsValidation, entryAt, hasFormulaOutput, isTableHeader, mergeAt, originalEntry, overlapsTable,
    populatedPositions, rangeHasMerges, readOnlyCell, readOnlySheet, sameValue, tableAt, validationAt
} from './entries.js';
import { bounds, hasVisibleSelection, heightOf, positionVisible, widthOf } from './geometry.js';
import { indexRanges } from './index-workbook.js';
import { sortScanLimit } from './limits.js';
import { session } from './session.js';
import { authoring, cursor, edits, gesture, inputState, model, submission } from './state.js';
import { hasData } from './tables.js';

export const sheetCommands = new Set(['addSheet', 'renameSheet', 'deleteSheet', 'moveSheet', 'duplicateSheet']);

const defaultLinkShortcut = {
    label: mac ? '⌘+K' : 'Ctrl+K', aria: 'Control+k Meta+k', shortcut: mac ? 'Meta+K' : 'Control+K'
};
export const linkShortcut = () => window.CellBridgeCommands?.linkShortcut ?? defaultLinkShortcut;
export const internalLinkKeys = link => link.editable ? 'Enter ' + linkShortcut().aria : 'Enter';

export function canOpenInteractiveWorksheetAction() {
    return canAuthorStructure() && canInteractWithWorksheet();
}

function canInteractWithWorksheet() {
    return worksheetActionAvailable() && !model.peerRefreshPending && !inputState.edit && !gesture.dragging && !gesture.fillDrag && !gesture.axisResize;
}

export function canResizeAxis() {
    return model.workbook?.canWrite && !readOnlySheet(model.sheet) && !authoring.applying && !worksheetDialogOpen() &&
        !gesture.dragging && !gesture.fillDrag && !model.peerRefreshPending && (!inputState.edit || inputState.edit.sheet === model.sheet.name);
}

export function canWriteSheets() {
    return model.workbook?.canWrite === true && model.workbook.canEdit && !model.peerRefreshPending &&
        !submission.conflictRequiresReload && !session.recoveryMessage;
}

export function writableSheet(name) {
    const worksheet = model.workbook?.sheets.find(sheet => sheet.name === name);
    return worksheet && !worksheet.readOnly;
}

export function canManageSheet(name, navigationReason = sheetNavigationReason()) {
    return !navigationReason && !submission.changes && canWriteSheets() && writableSheet(name);
}

export function historyBlocked(transaction) {
    return !transaction || Boolean(transaction.restore && (model.peerRefreshPending || submission.conflictRequiresReload || session.recoveryMessage));
}

export function canUseHistory(transaction) {
    return !authoring.applying && (sheetCommands.has(transaction?.command?.kind)
        ? canWriteSheets() : !readOnlySheet(model.sheet));
}

export function submittedUndoCell(transaction) {
    if (!transaction || transaction.restore) return;
    const cells = submission.validationChanges?.get(transaction.sheet);
    return cells && transaction.changes.find(({ address, previous }) =>
        cells.has(address) && sameValue(previous, cells.get(address)))?.address;
}

// Header cells stay locked for paste, fill, clear and all ordinary cell writes.
export function canRenameHeader(worksheet, key) {
    return model.workbook?.canWrite && !readOnlySheet(worksheet) &&
        worksheet.editableHeaders.has(key) && !worksheet.links.has(key) && !worksheet.internalLinks.has(key) &&
        !worksheet.blockedLinks.has(key);
}

export function canEditHeader(key) {
    return canRenameHeader(model.sheet, key) && canAuthorStructure() && !worksheetDialogOpen() &&
        !cursor.filterView && !model.peerRefreshPending;
}

export const filterArrowWidth = 18;

export function hasFilterArrow(row, column) {
    const range = model.sheet.autoFilter;
    return range && row === range.top && column >= range.left && column <= range.right;
}

export function canSortSelection(range) {
    if (gesture.dragging || submission.changes || model.peerRefreshPending || submission.conflictRequiresReload || session.recoveryMessage) return false;
    const tableBody = selectedTableBody(range);
    if (tableBody) return !sortRestriction(tableBody);
    // A sortable body may start after a header. Expanding columns cannot remove a restriction.
    const { top, bottom } = range;
    return !sortRestriction(bottom - top > 1 ? { ...range, top: top + 1 } : range);
}

function selectedTableBody({ top, bottom, left, right }) {
    const table = tableAt({ row: top, column: left });
    if (!table) return;
    const { startRow, endRow, startColumn, endColumn } = table.range;
    const firstDataRow = startRow - 1 + Number(table.header);
    if (left === startColumn - 1 && right === endColumn - 1 && bottom === endRow - 1 &&
        (top === startRow - 1 || top === firstDataRow)) return { top: firstDataRow, bottom, left, right };
}

export function directTableSort(range) {
    const body = selectedTableBody(range);
    if (!body) return;
    // A whole table can still have related data immediately beside it.
    for (let row = range.top; row <= range.bottom; row++) {
        if (range.left > 0 && hasData(row, range.left - 1) ||
            range.right < columnCount - 1 && hasData(row, range.right + 1)) return;
    }
    return body;
}

export function sortRestriction(range) {
    const { top, bottom, left, right } = range;
    if (top >= bottom) return 'Select at least two data rows to sort.';
    if ((bottom - top + 1) * (right - left + 1) > sortScanLimit) return 'Select a smaller range to sort.';
    if (rangeHasMerges(model.sheet, range)) return 'The range contains merged cells.';
    if (containsValidation(range)) return 'The range contains validated inputs.';
    for (let column = left; column <= right; column++) {
        if (!widthOf(column)) return 'Column ' + columnName(column) + ' is hidden.';
    }
    const drafts = edits.pending.get(model.sheet.name);
    for (let row = top; row <= bottom; row++) {
        if (!heightOf(row)) return 'Row ' + (row + 1) + ' is hidden.';
        for (let column = left; column <= right; column++) {
            const cellAddress = address({ row, column });
            const cell = model.sheet.cells.get(cellAddress);
            const draft = drafts?.get(cellAddress);
            if (readOnlyCell(model.sheet, cellAddress)) return cellAddress + ' is read-only.';
            if (draft?.formula || (hasFormulaOutput(cell) && (!draft || sameValue(draft, originalEntry(model.sheet, cellAddress))))) {
                return cellAddress + ' contains a formula or a formula result.';
            }
        }
    }
    return '';
}

export function canEditSelection() {
    return hasVisibleSelection() && !readOnlySheet(model.sheet) &&
        (!inputState.edit || inputState.edit.sheet === model.sheet.name);
}

export function canAuthorStructure() {
    return model.workbook?.canWrite === true && !readOnlySheet(model.sheet) &&
        (!inputState.edit || inputState.edit.sheet === model.sheet.name) &&
        !submission.conflictRequiresReload && !session.recoveryMessage;
}

function selectedCellAddress() {
    if (!hasVisibleSelection() || cursor.selectedChart || cursor.end.rangeOrigin || !positionVisible(cursor.active) ||
        cursor.active.row !== cursor.end.row || cursor.active.column !== cursor.end.column || model.peerRefreshPending ||
        submission.conflictRequiresReload || session.recoveryMessage || (inputState.edit && inputState.edit.sheet !== model.sheet.name)) return;
    return address(cursor.active);
}

export function selectedNote() {
    const range = selectedCellAddress();
    if (!range) return;
    const text = model.sheet.notes.get(range);
    const editable = model.sheet.canEditNotes && canAuthorStructure();
    if (!editable && !text) return;
    const { value, formula } = inputState.edit ?? entryAt(model.sheet, range);
    return { range, text, editable, value, formula, label: !text ? 'Add note' : editable ? 'Edit note' : 'View note' };
}

export function selectedHyperlink() {
    const range = selectedCellAddress();
    if (!range || model.sheet.blockedLinks.has(range)) return;
    const url = model.sheet.links.get(range);
    const internal = model.sheet.internalLinks.get(range);
    const entry = inputState.edit ?? entryAt(model.sheet, range);
    const canAdd = !url && !internal && !readOnlyCell(model.sheet, range) && entry.value !== '';
    const allowWeb = Boolean(url || canAdd && !mergeAt(cursor.active));
    const allowInternal = Boolean(internal || canAdd && !entry.formula);
    // Only a supported server-projected link may bypass its own cell lock.
    const editable = canAuthorStructure() && !model.sheet.cells.get(range)?.fixedImportedResult &&
        (internal ? internal.editable : allowWeb || allowInternal);
    if (!editable && !url && !internal) return;
    return { range, url, internal, allowWeb, allowInternal, editable, value: entry.value, formula: entry.formula,
        label: !url && !internal ? 'Add link' : editable ? 'Edit link' : 'View link' };
}

export function panelSelection() {
    return { worksheet: model.sheet, selection: rangeLabel(bounds()), pending: edits.pending, chart: cursor.selectedChart };
}

export function panelReview(target) {
    if (target.worksheet !== model.sheet || target.pending !== edits.pending || model.peerRefreshPending)
        return 'The worksheet changed. Close this panel and review the selection.';
    if (inputState.edit) return 'Finish editing the cell first.';
    if (cursor.selectedChart !== target.chart || target.selection !== rangeLabel(bounds()))
        return 'Return to ' + (target.chartTarget?.title ?? target.selection) + ' to apply this change.';
    if (target.keyColumn !== undefined && target.keyColumn !== cursor.active.column)
        return 'Select the range starting in column ' + columnName(target.keyColumn) + ' to sort by that column.';
    return '';
}

export function worksheetDialogOpen() {
    return structureOpen() || sortDialog.open || filterDialog.open;
}

export function sheetNavigationReason() {
    if (authoring.applying) return 'Wait for the save to finish.';
    if (!inspector.hidden) return 'Finish editing in the side pane first.';
    if (worksheetDialogOpen()) return 'Finish the open dialog first.';
}

export function canOpenWorksheetAction() {
    return canAuthorStructure() && worksheetActionAvailable();
}

export function worksheetActionAvailable() {
    return !authoring.applying && !submission.changes && !worksheetDialogOpen();
}

export function canOpenContextMenu(anchor) {
    if (!window.CellBridgeMenu || gesture.chartDrag) return false;
    const viewable = anchor === grid
        ? model.sheet?.links.has(address(cursor.active)) || model.sheet?.internalLinks.has(address(cursor.active)) || model.sheet?.notes.has(address(cursor.active))
        : anchor?.matches('.external-link, .internal-link, .has-note');
    if (viewable && canInteractWithWorksheet()) return true;
    return canOpenInteractiveWorksheetAction();
}

export function isContextMenuKey(event) {
    return !event.isComposing && !event.altKey && !event.ctrlKey && !event.metaKey &&
        (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10'));
}

export function selectionTarget({ top, bottom, left, right } = bounds()) {
    return { first: { row: top, column: left }, last: { row: bottom, column: right } };
}

export function canManageNames() {
    return canAuthorStructure() && !cursor.selectedChart && !cursor.filterView && !model.peerRefreshPending;
}

export function canNameSelection() {
    return canManageNames() && hasVisibleSelection();
}

export const validationCellLimit = 10000;

export function validationTarget(dropdownOnly = false) {
    const layout = model.sheet?.layout;
    if ((dropdownOnly ? layout?.canEditDropdowns : layout?.canEditValidations) !== true ||
        !canAuthorStructure() || !hasVisibleSelection() ||
        cursor.selectedChart || cursor.filterView || model.peerRefreshPending) return;
    const range = bounds();
    const { top, bottom, left, right } = range;
    const rule = validationAt(model.sheet, address({ row: top, column: left }));
    if (rule) {
        if (rule.ranges.length !== 1 || (dropdownOnly ? !rule.literalList : !rule.editable)) return;
        const [whole] = indexRanges(rule.ranges, 'validation');
        // A merged cell can display a wider rectangle than its validation target.
        const merge = mergeAt({ row: top, column: left });
        const oneCell = top === bottom && left === right || merge && merge.anchor.row === top &&
            merge.anchor.column === left && merge.bottom === bottom && merge.right === right;
        if (!oneCell && rangeLabel(range) !== rangeLabel(whole)) return;
        return { ...selectionTarget(whole), rule };
    }
    if (containsValidation(range) || (bottom - top + 1) * (right - left + 1) > validationCellLimit ||
        dropdownOnly && (rangeHasMerges(model.sheet, range) || overlapsTable(selectionTarget(range)))) return;
    if (model.sheet.readOnlyRows.some(other => other.top <= bottom && other.bottom >= top &&
        other.left <= right && other.right >= left)) return;
    for (const { key } of populatedPositions(range)) if (readOnlyCell(model.sheet, key)) return;
    return selectionTarget(range);
}

export function canHideRange(offsets, start, end) {
    return offsets[start] > offsets[0] || offsets[end + 1] < offsets.at(-1);
}

export function bandingLabel(show) {
    return show ? 'Show banded rows' : 'Hide banded rows';
}

export function tableActions(table, { first, last }) {
    const commands = ['styleTable'];
    const withinTable = last.row < table.range.endRow && last.column < table.range.endColumn;
    if (withinTable) commands.push('toggleTableBandedRows');
    if (containsValidation(gridBounds(table.range))) return commands;
    commands.push('resizeTable', 'deleteTable');
    if (withinTable) commands.push('renameTable');
    if (table.header && first.row === last.row && first.column === last.column) {
        if (isTableHeader(table, first, last)) {
            if (canEditHeader(address(first))) commands.unshift('renameTableHeader');
        } else {
            commands.push('setTableColumnFormula');
            if (table.calculatedColumns?.includes(first.column + 1)) commands.push('clearTableColumnFormula');
        }
        commands.push('toggleTableTotals');
    }
    return commands;
}
