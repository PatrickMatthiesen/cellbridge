export const rowCount = 10000;
export const columnCount = 128;

export const columnName = column => column < 26
    ? String.fromCharCode(65 + column)
    : String.fromCharCode(64 + Math.floor(column / 26), 65 + column % 26);
export const columnNames = Array.from({ length: columnCount }, (_, column) => columnName(column));
const columnIndexes = new Map(columnNames.map((name, column) => [name, column]));
export const gridRange = 'A1:' + columnNames.at(-1) + rowCount;
export const address = ({ row, column }) => columnNames[column] + (row + 1);
export function parseAddress(text) {
    const parts = /^\$?([A-Z]{1,2})\$?([1-9]\d{0,4})$/.exec(text.trim().toUpperCase());
    if (!parts) return null;
    const row = Number(parts[2]) - 1;
    const column = columnIndexes.get(parts[1]);
    return column !== undefined && row < rowCount ? { row, column } : null;
}

export const clamp = (number, count) => Math.min(count - 1, Math.max(0, number));
export const cellId = cellAddress => 'cell-' + cellAddress;
export const positionIndex = ({ row, column }) => row * columnCount + column;

export function positionFromEvent(event) {
    return positionFromCell(event.target);
}

export function positionFromCell(target) {
    const cell = target?.closest('.cell');
    return cell ? { row: Number(cell.dataset.row), column: Number(cell.dataset.column) } : null;
}

export function rangeLabel({ top, bottom, left, right }) {
    return rangeAddress({ row: top, column: left }, { row: bottom, column: right });
}

export const atIndex = index => ({ row: Math.floor(index / columnCount), column: index % columnCount });

export function validGridRange({ startRow, startColumn, endRow, endColumn }) {
    return [startRow, startColumn, endRow, endColumn].every(Number.isInteger) &&
        startRow >= 1 && startColumn >= 1 && endRow >= startRow && endColumn >= startColumn &&
        endRow <= rowCount && endColumn <= columnCount;
}

export function gridBounds({ startRow, startColumn, endRow, endColumn }) {
    return { top: startRow - 1, left: startColumn - 1, bottom: endRow - 1, right: endColumn - 1 };
}

export function rangeAddress(first, last) {
    const start = address(first);
    const end = address(last);
    return start === end ? start : start + ':' + end;
}
