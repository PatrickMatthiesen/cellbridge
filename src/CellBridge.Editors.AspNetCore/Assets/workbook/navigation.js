import { address, columnCount, parseAddress, positionIndex, rowCount } from './addresses.js';
import { grid, inputNavigation, nextInput, previousInput } from './elements.js';
import { entryAt, formatDifference, isBlankEntry, mergeAt } from './entries.js';
import { finishEdit } from './formulas.js';
import {
    anchorAt, axisStep, columnOffsets, frozenRows, hasVisibleSelection, headingHeight, heightOf, indexAt,
    nearestVisiblePosition, rowOffsets, selectionEndVisible, topOf, widthOf
} from './geometry.js';
import { inputColumns, inputRow } from './inputs.js';
import { select } from './selection.js';
import { cursor, edits, inputState, model } from './state.js';

function selectInput(step) {
    let nearest;
    let wrapped;
    const closer = (position, other) => !other || step * (positionIndex(position) - positionIndex(other)) < 0;
    for (const [column, spans] of inputColumns.entries()) {
        if (!spans?.length) continue;
        const from = cursor.active.row + ((column - cursor.active.column) * step <= 0 ? step : 0);
        const row = inputRow(spans, from, step);
        if (row !== undefined && closer({ row, column }, nearest)) nearest = { row, column };
        const edge = { row: step > 0 ? spans[0].top : spans.at(-1).bottom, column };
        if (closer(edge, wrapped)) wrapped = edge;
    }
    if (nearest || wrapped) select(nearest ?? wrapped);
}

export const arrows = {
    ArrowUp: [-1, 0],
    ArrowDown: [1, 0],
    ArrowLeft: [0, -1],
    ArrowRight: [0, 1]
};

export function navigate(key, shift, wholeSheet = false) {
    if (key === 'Tab' && inputColumns) {
        selectInput(shift ? -1 : 1);
        return;
    }
    // A rendered merge can start in a hidden row or column. Move along its first visible row and column.
    const start = nearestVisiblePosition(cursor.active);
    if (!start) return;
    if (!hasVisibleSelection()) {
        select(start);
        return;
    }
    if (key === 'Tab') {
        const step = shift ? -1 : 1;
        const currentMerge = mergeAt(cursor.active);
        for (let cell = positionIndex(start) + step; cell >= 0 && cell < rowCount * columnCount; cell += step) {
            const row = Math.floor(cell / columnCount);
            const column = cell % columnCount;
            if (!heightOf(row)) {
                cell = row * columnCount + (step > 0 ? columnCount - 1 : 0);
            } else if (currentMerge && mergeAt({ row, column }) === currentMerge) {
                cell = row * columnCount + (step > 0 ? currentMerge.right : currentMerge.anchor.column);
            } else if (widthOf(column)) {
                select({ row, column });
                return;
            }
        }
        return;
    }
    const extend = (shift || cursor.extending) && key !== 'Enter';
    const endpoint = extend && selectionEndVisible() ? cursor.end : cursor.active;
    const from = endpoint === cursor.active ? start : nearestVisiblePosition(endpoint);
    if (key === 'Home' || key === 'End') {
        const last = key === 'End';
        if (wholeSheet && last) {
            select(lastUsedCell(), extend);
            return;
        }
        select({
            row: wholeSheet ? axisStep(rowOffsets, -1, 1) ?? from.row : from.row,
            column: axisStep(columnOffsets, last ? columnCount : -1, last ? -1 : 1) ?? from.column
        }, extend);
        return;
    }
    if (key === 'PageDown' || key === 'PageUp') {
        const step = key === 'PageDown' ? 1 : -1;
        const distance = Math.max(headingHeight, grid.clientHeight - topOf(frozenRows));
        const row = indexAt(rowOffsets, topOf(from.row) + step * distance);
        select({ ...from, row: heightOf(row) ? row : axisStep(rowOffsets, row, step) ?? from.row }, extend);
        return;
    }
    const [rowDelta, columnDelta] = key === 'Enter' ? [shift ? -1 : 1, 0] : arrows[key];
    if (wholeSheet) {
        select(dataBoundary(from, rowDelta, columnDelta), extend);
    } else {
        select(stepCell(from, rowDelta, columnDelta) ?? from, extend);
    }
}

function stepCell(from, rowDelta, columnDelta) {
    const merge = mergeAt(from);
    const row = merge && rowDelta ? (rowDelta > 0 ? merge.bottom : merge.anchor.row) : from.row;
    const column = merge && columnDelta ? (columnDelta > 0 ? merge.right : merge.anchor.column) : from.column;
    const nextRow = axisStep(rowOffsets, row, rowDelta);
    const nextColumn = axisStep(columnOffsets, column, columnDelta);
    if (nextRow !== null && nextColumn !== null) return { row: nextRow, column: nextColumn };
}

function dataBoundary(from, rowDelta, columnDelta) {
    const occupied = position => !isBlankEntry(entryAt(model.sheet, address(anchorAt(position))));
    const first = stepCell(from, rowDelta, columnDelta);
    if (!first) return from;
    const contiguous = occupied(from) && occupied(first);
    let last = from;
    for (let next = first; next; next = stepCell(next, rowDelta, columnDelta)) {
        if (contiguous && !occupied(next)) break;
        last = next;
        if (!contiguous && occupied(next)) break;
    }
    return last;
}

export function lastUsedCell() {
    let row = 0;
    let column = 0;
    function used(cellAddress, { row: cellRow, column: cellColumn }) {
        const entry = entryAt(model.sheet, cellAddress);
        const inherited = model.sheet.rowFormats.get(cellRow) ?? model.sheet.columnFormats.get(cellColumn) ?? model.sheet.defaultFormat;
        return !isBlankEntry(entry) || model.sheet.internalLinks.has(cellAddress) ||
            (inherited !== entry.format && Boolean(formatDifference(inherited, entry.format)));
    }
    function include(cellAddress) {
        const position = parseAddress(cellAddress);
        if (!used(cellAddress, position)) return;
        row = Math.max(row, position.row);
        column = Math.max(column, position.column);
    }
    for (const cellAddress of model.sheet.cells.keys()) include(cellAddress);
    for (const cellAddress of edits.pending.get(model.sheet.name)?.keys() ?? []) {
        if (!model.sheet.cells.has(cellAddress)) include(cellAddress);
    }
    for (const cellAddress of model.sheet.internalLinks.keys()) {
        if (!model.sheet.cells.has(cellAddress)) include(cellAddress);
    }
    for (const { anchor, bottom, right } of model.sheet.merges) {
        if ((bottom > row || right > column) && used(address(anchor), anchor)) {
            row = Math.max(row, bottom);
            column = Math.max(column, right);
        }
    }
    return {
        row: heightOf(row) ? row : axisStep(rowOffsets, row, -1) ?? axisStep(rowOffsets, row, 1) ?? row,
        column: widthOf(column) ? column : axisStep(columnOffsets, column, -1) ?? axisStep(columnOffsets, column, 1) ?? column
    };
}

export function bindInputNavigation() {
    for (const [button, step] of [[previousInput, -1], [nextInput, 1]]) {
        button.addEventListener('click', () => {
            if (inputNavigation.hidden || button.disabled) return;
            if (!finishEdit()) {
                inputState.edit?.input.focus({ preventScroll: true });
                return;
            }
            inputState.leaveGrid = false;
            selectInput(step);
            grid.focus({ preventScroll: true });
        });
    }
}
