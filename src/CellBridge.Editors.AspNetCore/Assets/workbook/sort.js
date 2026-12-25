import {
    canEditSelection, canSortSelection, directTableSort, panelSelection, worksheetDialogOpen
} from './actions.js';
import { address, columnCount, columnName, rangeLabel } from './addresses.js';
import { record } from './cells.js';
import { updateControls } from './controls.js';
import { setNotice } from './draft.js';
import {
    element, grid, sortApply, sortAscending, sortDescending, sortDialog, sortForm, sortHeader
} from './elements.js';
import {
    entryAt, hasFormulaOutput, isBlankEntry, numberPrecisionMessage, populatedPositions, tableAt, textOrder
} from './entries.js';
import { finishSelectionEdit } from './formulas.js';
import { bounds } from './geometry.js';
import { sortScanLimit } from './limits.js';
import { configureSort, showSortMessage, sortBody } from './panels.js';
import { session } from './session.js';
import { authoring, cursor, model, submission } from './state.js';

const sortScope = element('sort-scope');

function expandSortRange(range) {
    const { top, bottom, left: first, right: last } = range;
    if (last - first + 1 === columnCount || (bottom - top) * (last - first + 1) > sortScanLimit) return range;
    const populated = new Set();
    for (const { key, column } of populatedPositions({ top, bottom, left: 0, right: columnCount - 1 })) {
        const entry = entryAt(model.sheet, key);
        if (!isBlankEntry(entry) || hasFormulaOutput(model.sheet.cells.get(key))) populated.add(column);
    }
    let { left, right } = range;
    for (const { range: table } of model.sheet.layout?.tables ?? []) {
        if (table.startRow <= bottom + 1 && table.endRow >= top + 1 &&
            table.startColumn <= range.right + 1 && table.endColumn >= range.left + 1) {
            left = Math.min(left, table.startColumn - 1);
            right = Math.max(right, Math.min(columnCount, table.endColumn) - 1);
        }
    }
    while (populated.has(left - 1)) left--;
    while (populated.has(right + 1)) right++;
    return { top, bottom, left, right };
}

function sortSelection(direction) {
    if (sortAscending.disabled || worksheetDialogOpen() || !finishSelectionEdit()) return;
    const range = bounds();
    if (!canEditSelection() || !canSortSelection(range)) return;
    const body = directTableSort(range);
    if (body) {
        sortRows(body, direction, cursor.active.column, true, setNotice);
        grid.focus({ preventScroll: true });
        return;
    }
    const expanded = expandSortRange(range);
    const expandedLabel = rangeLabel(expanded);
    const selectedLabel = rangeLabel(range);
    authoring.sortTarget = { ...panelSelection(), range, expanded, direction, keyColumn: cursor.active.column };
    sortForm.reset();
    sortScope.hidden = expandedLabel === selectedLabel;
    sortDialog.setAttribute('aria-describedby', sortScope.hidden ? 'sort-key' : 'sort-key sort-warning');
    const table = tableAt({ row: range.top, column: cursor.active.column });
    sortHeader.checked = Boolean(table?.header && table.range.startRow === range.top + 1);
    sortHeader.disabled = sortHeader.checked;
    element('sort-heading').textContent = direction === 1 ? 'Sort ascending' : 'Sort descending';
    element('sort-key').textContent = 'Column ' + columnName(cursor.active.column) + ' is the sort key. Selected range ' + selectedLabel +
        '. Only values move. Formatting stays in place.';
    element('sort-expanded-range').textContent = 'Expand selection to ' + expandedLabel;
    element('sort-selection-range').textContent = 'Sort only ' + selectedLabel;
    setNotice();
    configureSort();
    const header = sortHeader.checked;
    window.CellBridgePanel.open(sortDialog, direction === 1 ? sortAscending : sortDescending, {
        modal: true,
        keepOpen: () => sortHeader.checked !== header || sortForm.elements.scope.value !== 'expanded'
    });
    const firstControl = sortScope.hidden ? (sortHeader.disabled ? sortApply : sortHeader) : sortScope.querySelector('input:checked');
    firstControl.focus({ preventScroll: true });
}

function applySort(event) {
    event.preventDefault();
    if (!sortDialog.open) return;
    configureSort();
    if (sortApply.disabled) return;
    const { direction, keyColumn } = authoring.sortTarget;
    const expand = sortForm.elements.scope.value !== 'selection';
    if (sortRows(sortBody(), direction, keyColumn, expand, showSortMessage)) sortDialog.close();
}

function sortRows(body, direction, keyColumn, expand, report) {
    const { top, bottom, left, right } = body;
    const keys = [];
    for (let row = top; row <= bottom; row++) {
        const cellAddress = address({ row, column: keyColumn });
        const entry = entryAt(model.sheet, cellAddress);
        const { value, numeric } = entry;
        if (numeric && !Number.isFinite(Number(value))) {
            report(numberPrecisionMessage(cellAddress));
            return false;
        }
        keys.push({ row, key: numeric ? Number(value) : isBlankEntry(entry) ? null : value });
    }
    keys.sort(({ key: a }, { key: b }) => {
        if (a === null || b === null) return Number(a === null) - Number(b === null);
        if (typeof a === 'number' && typeof b === 'number') return direction * (a - b);
        if (typeof a !== typeof b) return direction * (typeof a === 'number' ? -1 : 1);
        return direction * textOrder.compare(a, b);
    });
    setNotice();
    const sortRange = { ...body, sheet: model.sheet.name,
        checkLeft: expand && left > 0, checkRight: expand && right < columnCount - 1 };
    if (record(sortChanges(keys, top, left, right), sortRange)) return true;
    report(submission.notice);
    return false;
}

function* sortChanges(keys, top, left, right) {
    for (const [offset, { row }] of keys.entries()) {
        if (row === top + offset) continue;
        for (let column = left; column <= right; column++) {
            const { value, formula, numeric, literalType } = entryAt(model.sheet, address({ row, column }));
            yield { address: address({ row: top + offset, column }), entry: { value, formula, numeric, literalType } };
        }
    }
}

export function bindSort() {
    sortAscending.addEventListener('click', () => sortSelection(1));
    sortDescending.addEventListener('click', () => sortSelection(-1));
    sortForm.addEventListener('submit', applySort);
    sortForm.addEventListener('change', configureSort);
    element('sort-cancel').addEventListener('click', () => sortDialog.close());
    sortDialog.addEventListener('close', () => {
        if (sortDialog.open) return;
        authoring.sortTarget = undefined;
        updateControls();
        session.changed();
        if (!window.CellBridgePanel.redirected(sortDialog)) grid.focus({ preventScroll: true });
    });
}
