import { address, columnName } from './addresses.js';
import { updateValueBar } from './controls.js';
import { cellDisplay, displayedResult } from './display.js';
import { filterClear, grid } from './elements.js';
import { indexMatches } from './find-index.js';
import { formattedValue, generalNumber } from './format.js';
import {
    axisStep, frozenRows, hasVisibleSelection, heightOf, indexAt, reconcileSelection, rowOffsets, rowsAt100,
    topOf
} from './geometry.js';
import { sizeSheet } from './grid-view.js';
import { appearanceAt } from './paint.js';
import { renderGrid, renderSelection, reveal } from './render.js';
import { cancelFillDrag } from './selection.js';
import { cursor, inputState, model, transfer } from './state.js';

// A personal filter only changes row offsets. The workbook, edit history and
// formula inputs always use the original worksheet coordinates.
export function filterText(row, column) {
    const key = address({ row, column });
    const display = displayedResult(cellDisplay(model.sheet, key), key);
    if (display.numeric && display.format.numberFormat === 'general') return generalNumber(Number(display.raw), 15);
    return formattedValue(display, model.sheet.date1904, appearanceAt(key, row, column)?.numberCode).text;
}

export function* filterRows({ range, column, header }) {
    for (let row = range.top + Number(header); row <= range.bottom; row++) {
        if (rowsAt100[row] !== rowsAt100[row + 1]) yield { row, value: filterText(row, column) };
    }
}

export function refreshFilter() {
    if (!cursor.filterView || inputState.edit) return;
    const { hidden, selected, column } = cursor.filterView;
    const next = new Set();
    let total = 0;
    for (const { row, value } of filterRows(cursor.filterView)) {
        total++;
        if (!selected.has(value)) next.add(row);
    }
    filterClear.firstElementChild.textContent = 'Filter view · ' + columnName(column) + ' · ' + (total - next.size) + ' of ' + total;
    if (hidden && hidden.size === next.size && [...next].every(row => hidden.has(row))) return;
    cursor.filterView.hidden = next;
    redrawFilteredRows();
}

export function redrawFilteredRows() {
    cancelFillDrag();
    transfer.pasteTextTarget = undefined;
    const scroll = grid.scrollTop;
    const first = indexAt(rowOffsets, scroll + topOf(frozenRows));
    const inset = scroll + topOf(frozenRows) - topOf(first);
    const previous = cursor.active;
    sizeSheet();
    if (scroll) grid.scrollTop = Math.max(0, topOf(first) - topOf(frozenRows) + Math.min(inset, heightOf(first)));
    if (cursor.filterView?.hidden.has(cursor.active.row)) {
        const below = axisStep(rowOffsets, cursor.active.row, 1);
        const row = below !== null && below <= cursor.filterView.range.bottom ? below : axisStep(rowOffsets, cursor.active.row, -1);
        if (row !== null && row >= cursor.filterView.range.top) cursor.active = cursor.end = { row, column: cursor.active.column };
    }
    reconcileSelection();
    indexMatches();
    renderSelection(true);
    if (previous !== cursor.active && hasVisibleSelection()) reveal(cursor.active, true);
    else renderGrid(true);
    updateValueBar();
}
