import { objects } from './dom.js';
import { mayAuthor } from './guards.js';
import { canChangeTableLayout, tableLayoutTarget } from './shapes.js';
import { selection } from './state.js';

export function cellAt(row, column) {
    const table = selection.shape?.table;
    if (!table || !table.rows[row] || column < 0 || column >= table.columns.length) return;
    for (let r = row; r >= 0; r--) {
        const cell = table.rows[r].cells.find(cell => r + cell.rowSpan > row &&
            cell.column <= column && cell.column + cell.colSpan > column);
        if (cell) return { ...cell, row: r };
    }
}

export function rangeForCells() {
    if (!selection.cell || !selection.anchor) return;
    const row = Math.min(selection.cell.row, selection.anchor.row);
    const column = Math.min(selection.cell.column, selection.anchor.column);
    const endRow = Math.max(selection.cell.row + selection.cell.rowSpan, selection.anchor.row + selection.anchor.rowSpan);
    const endColumn = Math.max(selection.cell.column + selection.cell.colSpan, selection.anchor.column + selection.anchor.colSpan);
    return { row, column, rows: endRow - row, columns: endColumn - column };
}

export function cellFormatReason() {
    const table = selection.shape.table;
    if (!mayAuthor() || !table.canEdit) return 'Cell formatting is unavailable.';
    const { row, column, rows, columns } = rangeForCells();
    // The server skips covered cells inside a range, but the starting coordinate must be visible.
    if (!table.rows[row].cells.some(cell => cell.column === column))
        return 'Start the selection at the first cell of the merged region.';
    for (let r = row; r < row + rows; r++) {
        if (table.rows[r].cells.some(cell => cell.column >= column && cell.column < column + columns && cell.formatReadOnly))
            return 'The selection contains a cell with read-only formatting.';
    }
    return '';
}

export function selectedCellElement() {
    return selection.cell && objects.get(selection.shape)?.querySelector(
        `[data-row="${selection.cell.row}"][data-column="${selection.cell.column}"]`);
}

export function tableEdit(kind, fields) {
    const layout = kind.startsWith('table') && !kind.startsWith('tableText');
    return { kind, shape: selection.shape.id, ...layout && tableLayoutTarget(selection.shape), ...fields };
}

export function mayEditTableLayout() {
    return mayAuthor() && selection.cell && canChangeTableLayout(selection.shape);
}
