import { clamp, columnCount, rowCount } from './addresses.js';
import { grid } from './elements.js';
import { mergeAt } from './entries.js';
import { cursor, edits, model } from './state.js';

// WebKit can omit inherited properties while the grid is hidden at startup.
const style = getComputedStyle(document.documentElement);
const baseRow = parseFloat(style.getPropertyValue('--row-height'));
const baseColumn = parseFloat(style.getPropertyValue('--column-width'));
export const baseFont = parseFloat(style.getPropertyValue('--cell-font'));
export const gridFontFamily = style.fontFamily || 'sans-serif';
export const cellTextContext = typeof CanvasRenderingContext2D === 'function'
    ? document.createElement('canvas').getContext('2d') : null;
export let headingHeight = baseRow;
export let rowOffsets;
export let columnOffsets;
export let hasHiddenRows, hasHiddenColumns;
export let frozenRows = 0;
export let frozenColumns = 0;
export let rowsAt100;
export let columnsAt100;
export let zoom = 100;
const baseHeaderWidth = parseFloat(style.getPropertyValue('--row-header'));
export let headerWidth = baseHeaderWidth;

export const leftOf = column => columnOffsets[column];
export const topOf = row => rowOffsets[row];
export const widthOf = column => leftOf(column + 1) - leftOf(column);
export const heightOf = row => topOf(row + 1) - topOf(row);

export const anchorAt = position => mergeAt(position)?.anchor ?? position;
export const positionVisible = ({ row, column }) => heightOf(row) > 0 && widthOf(column) > 0;
export const selectionEndVisible = () => cursor.end.rangeOrigin ? positionVisible(cursor.end) : cellVisible(cursor.end);
export const hasVisibleSelection = () => Boolean(model.sheet && cellVisible(cursor.active) && selectionEndVisible() &&
    (!cursor.end.rangeOrigin || positionVisible(cursor.end.rangeOrigin)));
export function bounds() {
    const start = cursor.end.rangeOrigin ?? cursor.active;
    return {
        top: Math.min(start.row, cursor.end.row),
        bottom: Math.max(start.row, cursor.end.row),
        left: Math.min(start.column, cursor.end.column),
        right: Math.max(start.column, cursor.end.column)
    };
}

export function cellVisible(position, merge = mergeAt(position)) {
    const { row, column } = position;
    if (merge && (row !== merge.anchor.row || column !== merge.anchor.column)) return false;
    return topOf((merge?.bottom ?? row) + 1) > topOf(row) &&
        leftOf((merge?.right ?? column) + 1) > leftOf(column);
}

export function nearestVisiblePosition({ row, column }) {
    const nearest = (offsets, index) => offsets[index + 1] > offsets[index] ? index
        : axisStep(offsets, index, 1) ?? axisStep(offsets, index, -1);
    const visibleRow = nearest(rowOffsets, row);
    const visibleColumn = nearest(columnOffsets, column);
    if (visibleRow === null || visibleColumn === null) return null;
    return { row: visibleRow, column: visibleColumn };
}

export function reconcileSelection() {
    if (cursor.end.rangeOrigin) {
        // A covered destination has no rendered cell. Saving must not move Delete to its anchor.
        if (positionVisible(cursor.active) && positionVisible(cursor.end.rangeOrigin) && positionVisible(cursor.end)) return;
        cursor.end = cursor.active;
    }
    cursor.active = anchorAt(cursor.active);
    cursor.end = anchorAt(cursor.end);
    if (hasVisibleSelection()) return;
    const position = nearestVisiblePosition(cursor.active);
    cursor.active = cursor.end = position ? anchorAt(position) : cursor.active;
}

function axisPixels(axis) {
    const layout = model.sheet?.layout;
    const row = axis === 'row';
    const toPixels = row ? rowPixels : columnPixels;
    const fallback = row
        ? layout ? rowPixels(layout.defaultRowHeight ?? 15) : baseRow
        : layout ? columnPixels(layout.defaultColumnWidth ?? 64 / 7) : baseColumn;
    const dimensions = displayedSizes(axis);
    return index => {
        const size = dimensions?.[index + 1];
        return Number.isFinite(size) && size >= 0 ? toPixels(size) : fallback;
    };
}

function offsets(count, start, pixels, percent = zoom) {
    const values = [start];
    for (let index = 0; index < count; index++) {
        values.push(values[index] + Math.round(pixels(index) * percent / 100));
    }
    return values;
}

// Measure from the original dimensions. Scaling the already-rounded offsets
// can make successive Fit clicks alternate between two clipped ranges.
export function fitRangeZoom({ top, left, bottom, right }, minimum, maximum) {
    const width = axisPixels('column');
    const height = axisPixels('row');
    const { frozenColumns = 0, frozenRows = 0 } = model.sheet.layout ?? {};
    function fits(percent, space, pixels, first, last, frozen, hidden) {
        for (let index = 0; index <= last; index++) {
            if (index < first && index >= frozen || hidden?.has(index)) continue;
            space -= Math.round(pixels(index) * percent / 100);
            if (space < 0) return false;
        }
        return true;
    }
    while (minimum < maximum) {
        const percent = Math.ceil((minimum + maximum) / 2);
        const heading = headingHeight ? Math.round(baseRow * percent / 100) : 0;
        if (fits(percent, grid.clientWidth - headerWidth - 2, width, left, right, frozenColumns) &&
            fits(percent, grid.clientHeight - heading - 2, height, top, bottom, frozenRows, cursor.filterView?.hidden)) {
            minimum = percent;
        } else maximum = percent - 1;
    }
    return minimum;
}

export function indexAt(values, coordinate) {
    let low = 0;
    let high = values.length - 1;
    while (low < high) {
        const middle = Math.ceil((low + high) / 2);
        if (values[middle] <= coordinate) low = middle;
        else high = middle - 1;
    }
    return clamp(low, values.length - 1);
}

// Keep a scrollable strip even when a saved freeze is larger than this viewport.
// The full counts stay on the worksheet and are reapplied after resize or zoom.
function frozenCount(count, offsets, viewport, reserve) {
    if (!Number.isInteger(count) || count <= 0 || count >= offsets.length - 1) return 0;
    const limit = viewport - Math.min(reserve, (viewport - offsets[0]) / 2);
    return Math.min(count, indexAt(offsets, limit));
}

export function measurePanes(force) {
    const layout = model.sheet?.layout;
    const row = frozenCount(layout?.frozenRows, rowOffsets, grid.clientHeight, baseRow * zoom / 100);
    const column = frozenCount(layout?.frozenColumns, columnOffsets, grid.clientWidth, baseColumn * zoom / 100);
    if (!force && row === frozenRows && column === frozenColumns) return false;
    frozenRows = row;
    frozenColumns = column;
    return true;
}

export function measureSheet() {
    const heights = axisPixels('row');
    const widths = axisPixels('column');
    rowOffsets = offsets(rowCount, headingHeight, heights);
    columnOffsets = offsets(columnCount, headerWidth, widths);
    rowsAt100 = zoom === 100 ? rowOffsets : offsets(rowCount, headingHeight ? baseRow : 0, heights, 100);
    columnsAt100 = zoom === 100 ? columnOffsets : offsets(columnCount, headerWidth, widths, 100);
    hasHiddenRows = rowsAt100.some((value, i) => i > 0 && value === rowsAt100[i - 1]);
    hasHiddenColumns = columnsAt100.some((value, i) => i > 0 && value === columnsAt100[i - 1]);
    // Keep native dimensions for sizing and unhide commands, even at 100% zoom.
    if (cursor.filterView) {
        let removed = 0;
        rowOffsets = rowOffsets.map((offset, index) => {
            if (cursor.filterView.hidden.has(index - 1)) removed += offset - rowOffsets[index - 1];
            return offset - removed;
        });
    }
}

// Column widths use the Normal font's maximum digit width, seven pixels for Calibri 11.
export const columnDigitWidth = 7;
export const columnPixels = width => Math.floor(width * columnDigitWidth);
export const rowPixels = points => points * 4 / 3;
export const maximumAxisSize = { row: 409, column: 255 };

export function setZoomLevel(percent, headings) {
    zoom = percent;
    headingHeight = headings ? Math.round(baseRow * zoom / 100) : 0;
    headerWidth = headings ? baseHeaderWidth : 0;
}

export function savedSizes(worksheet, axis) {
    return axis === 'row' ? worksheet?.layout?.rowHeights : worksheet?.layout?.columnWidths;
}

export function displayedSizes(axis) {
    const original = savedSizes(model.sheet, axis);
    if (!edits.dimensions.size) return original;
    const sizes = { ...original };
    for (const change of edits.dimensions.values()) {
        if (change.sheet !== model.sheet?.name || change.axis !== axis) continue;
        if (change.size == null) delete sizes[change.index];
        else sizes[change.index] = change.size;
    }
    return sizes;
}

export function cellInRange(cell, row, column, { top, bottom, left, right, exact }) {
    if (row < top || row > bottom || column < left || column > right) return false;
    if (!exact || cell.getAttribute('aria-readonly') !== 'true') return true;
    const rowSpan = Number(cell.getAttribute('aria-rowspan')) || 1;
    const columnSpan = Number(cell.getAttribute('aria-colspan')) || 1;
    return row + rowSpan - 1 <= bottom && column + columnSpan - 1 <= right;
}

export function outsideSpan(first, last, otherFirst, otherLast, update) {
    for (let index = first; index <= Math.min(last, otherFirst - 1); index++) update(index);
    for (let index = Math.max(first, otherLast + 1); index <= last; index++) update(index);
}

// The pinned and scrolling parts of a range meet at the pane edge. Only the
// scrolling part can shrink. Clip overlays that scroll behind a frozen cell.
function projectSpan(start, size, edge, scroll) {
    if (start >= edge) return { start, size, clip: Math.max(0, edge + scroll - start) };
    const pinned = Math.min(size, edge - start);
    return { start: start + scroll, size: Math.max(pinned, size - scroll), clip: 0 };
}

export function projectBox({ top, left, width, height }, { scrollLeft, scrollTop }) {
    return {
        x: projectSpan(left, width, leftOf(frozenColumns), scrollLeft),
        y: projectSpan(top, height, topOf(frozenRows), scrollTop)
    };
}

export function placeBox(layer, box, scroll = grid) {
    const { x, y } = projectBox(box, scroll);
    layer.style.top = y.start + 'px';
    layer.style.left = x.start + 'px';
    layer.style.width = x.size + 'px';
    layer.style.height = y.size + 'px';
    layer.style.clipPath = (frozenRows || frozenColumns) && (x.clip || y.clip)
        ? `inset(${y.clip}px 0 0 ${x.clip}px)` : '';
}

export function rangeBox({ top, bottom, left, right }) {
    return {
        top: topOf(top), left: leftOf(left),
        width: leftOf(right + 1) - leftOf(left), height: topOf(bottom + 1) - topOf(top)
    };
}

export function placeRange(layer, range, scroll) {
    placeBox(layer, rangeBox(range), scroll);
}

export function activeBox() {
    const { row, column } = cursor.active;
    const merge = mergeAt(cursor.active);
    return rangeBox({ top: row, left: column, bottom: merge?.bottom ?? row, right: merge?.right ?? column });
}

export function axisStep(offsets, start, step) {
    if (!step) return start;
    for (let index = start + step; index >= 0 && index < offsets.length - 1; index += step) {
        if (offsets[index + 1] > offsets[index]) return index;
    }
    return null;
}

export function sheetCoordinate(point, offsets, frozen, scroll, viewport) {
    const coordinate = Math.max(offsets[0], Math.min(point, viewport - 1));
    return Math.min(offsets.at(-1) - 1, coordinate < offsets[frozen] ? coordinate : coordinate + scroll);
}
