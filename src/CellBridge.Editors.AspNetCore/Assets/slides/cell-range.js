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
        if (cell) return { ...cell, row: r, gridRow: row, gridColumn: column };
    }
}

export function rangeForCells() {
    if (!selection.cell || !selection.anchor) return;
    const { cell, anchor } = selection;
    const row = Math.min(cell.row, anchor.row);
    const column = Math.min(cell.column, anchor.column);
    const endRow = Math.max(cell.row + cell.rowSpan, anchor.row + anchor.rowSpan);
    const endColumn = Math.max(cell.column + cell.colSpan, anchor.column + anchor.colSpan);
    return includeMergedCells(selection.shape.table, { row, column, rows: endRow - row, columns: endColumn - column });
}

function includeMergedCells(table, range) {
    // Expanding one edge can bring another merged cell into the rectangle.
    let expanded;
    do {
        expanded = false;
        for (const [row, data] of table.rows.entries()) {
            for (const { column, rowSpan, colSpan } of data.cells) {
                if (rowSpan === 1 && colSpan === 1 || !cellInRange(row, column, rowSpan, colSpan, range)) continue;
                const top = Math.min(range.row, row);
                const left = Math.min(range.column, column);
                const bottom = Math.max(range.row + range.rows, row + rowSpan);
                const right = Math.max(range.column + range.columns, column + colSpan);
                if (top === range.row && left === range.column && bottom === range.row + range.rows &&
                    right === range.column + range.columns) continue;
                range = { row: top, column: left, rows: bottom - top, columns: right - left };
                expanded = true;
            }
        }
    } while (expanded);
    return range;
}

export function cellInRange(row, column, rowSpan, colSpan, range) {
    return row < range.row + range.rows && row + rowSpan > range.row &&
        column < range.column + range.columns && column + colSpan > range.column;
}

export function cellsInRange(table, range) {
    const cells = [];
    for (let row = range.row; row < range.row + range.rows; row++) {
        for (const cell of table.rows[row].cells) {
            if (cell.column >= range.column && cell.column < range.column + range.columns) cells.push({ row, cell });
        }
    }
    return cells;
}

export function cellFormatReason() {
    const table = selection.shape.table;
    if (!mayAuthor() || !table.canEdit) return 'Cell formatting is unavailable.';
    if (cellsInRange(table, rangeForCells()).some(({ cell }) => cell.formatReadOnly))
        return 'The selection contains a cell with read-only formatting.';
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
