import { canRenameHeader, filterArrowWidth, hasFilterArrow, internalLinkKeys, linkShortcut } from './actions.js';
import { address, cellId, clamp, columnCount, rowCount } from './addresses.js';
import { editor, element, fillPreview, formulaReferences, grid, rows } from './elements.js';
import { mergeAt, readOnlyCell, validationAt } from './entries.js';
import { matches } from './find-index.js';
import {
    activeBox, bounds, cellInRange, cellVisible, columnOffsets, frozenColumns, frozenRows, hasVisibleSelection,
    heightOf, indexAt, leftOf, outsideSpan, placeBox, placeRange, projectBox, rangeBox, rowOffsets, topOf,
    widthOf
} from './geometry.js';
import {
    axisHeader, columnHeaders, filterArrow, gridItem, sizePanes, updateContextHeaderStops
} from './grid-view.js';
import { inputColumns, inputRow } from './inputs.js';
import {
    appearanceAt, paintGridlines, paintRowLabels, renderedCell, renderedRows, tablePaintForRow, updateCellContent
} from './paint.js';
import { cursor, gesture, inputState, model } from './state.js';

const selection = element('selection');

const referenceBoxes = new WeakMap();

export let renderedWindow;

export let paintedRange;
let paintedActive;

export function updateActiveDescendant() {
    updateContextHeaderStops();
    const id = renderedCell(cursor.active)?.id ?? null;
    if (grid.getAttribute('aria-activedescendant') === id) return;
    if (id) grid.setAttribute('aria-activedescendant', id);
    else grid.removeAttribute('aria-activedescendant');
}

function setCellSelected(cell, selected) {
    cell.classList.toggle('selected', selected);
    cell.setAttribute('aria-selected', selected);
}

function paintRangeDifference(range, other, selected) {
    const { top, bottom, left, right } = range;
    const { top: otherTop, bottom: otherBottom, left: otherLeft, right: otherRight } =
        other ?? { top: Infinity, bottom: Infinity, left: Infinity, right: Infinity };
    outsideSpan(left, right, otherLeft, otherRight, column => columnHeaders[column].classList.toggle('selected', selected));
    for (const [row, rendered] of renderedRows) {
        if (row < top || row > bottom) continue;
        const otherIncludesRow = row >= otherTop && row <= otherBottom;
        if (!otherIncludesRow) rendered.header?.classList.toggle('selected', selected);
        for (const [column, cell] of rendered.cells) {
            if (!cellInRange(cell, row, column, range) || (other && cellInRange(cell, row, column, other))) continue;
            setCellSelected(cell, selected);
        }
    }
}

export function renderSelection(force = false) {
    selection.hidden = !hasVisibleSelection();
    let { top, bottom, left, right } = bounds();
    const activeMerge = mergeAt(cursor.active);
    const exact = Boolean(cursor.end.rangeOrigin);
    if (!exact) {
        for (const merge of [activeMerge, mergeAt(cursor.end)]) {
            if (!merge) continue;
            bottom = Math.max(bottom, merge.bottom);
            right = Math.max(right, merge.right);
        }
    }
    const changed = !paintedRange || paintedRange.top !== top || paintedRange.bottom !== bottom ||
        paintedRange.left !== left || paintedRange.right !== right || paintedRange.exact !== exact;
    if (changed) {
        const range = { top, bottom, left, right, exact };
        if (paintedRange) paintRangeDifference(paintedRange, range, false);
        paintRangeDifference(range, paintedRange, true);
        paintedRange = range;
    }
    if (changed || force) placeRange(selection, { top, bottom, left, right });
    const activeChanged = !paintedActive || paintedActive.row !== cursor.active.row || paintedActive.column !== cursor.active.column;
    if (activeChanged) {
        if (paintedActive) renderedCell(paintedActive)?.classList.remove('active');
        renderedCell(cursor.active)?.classList.add('active');
        paintedActive = cursor.active;
    }
}

export function positionReferences(scroll = { scrollLeft: grid.scrollLeft, scrollTop: grid.scrollTop }) {
    for (const outline of formulaReferences.children) {
        if (!referenceBoxes.has(outline)) {
            const { top, left, width, height } = outline.style;
            referenceBoxes.set(outline, { top: parseFloat(top), left: parseFloat(left),
                width: parseFloat(width), height: parseFloat(height) });
        }
        placeBox(outline, referenceBoxes.get(outline), scroll);
    }
}

function sizeSplitMerges(scroll) {
    for (const { anchor, right, bottom } of renderedWindow.crossings) {
        const cell = renderedCell(anchor);
        const box = rangeBox({ top: anchor.row, left: anchor.column, bottom, right });
        const { x, y } = projectBox(box, scroll);
        cell.style.width = x.size + 'px';
        cell.style.height = y.size + 'px';
    }
}

export function renderGrid(force = false) {
    if (!model.sheet || grid.hidden) {
        if (force) {
            renderedRows.clear();
            renderedWindow = undefined;
            rows.replaceChildren();
            updateActiveDescendant();
        }
        return;
    }
    const resized = sizePanes();
    const { scrollLeft, scrollTop, clientWidth, clientHeight } = grid;
    const scroll = { scrollLeft, scrollTop };
    if (resized || frozenRows || frozenColumns) {
        if (paintedRange) placeRange(selection, paintedRange, scroll);
        if (gesture.fillDrag?.target) placeRange(fillPreview, gesture.fillDrag.target, scroll);
        if (inputState.edit?.input === editor) placeBox(editor, activeBox(), scroll);
        positionReferences(scroll);
    }
    force ||= resized;
    const firstRow = Math.max(frozenRows, indexAt(rowOffsets, scrollTop + topOf(frozenRows)) - 2);
    const lastRow = clamp(indexAt(rowOffsets, scrollTop + clientHeight) + 2, rowCount);
    const firstColumn = Math.max(frozenColumns, indexAt(columnOffsets, scrollLeft + leftOf(frozenColumns)) - 1);
    const lastColumn = clamp(indexAt(columnOffsets, scrollLeft + clientWidth) + 1, columnCount);
    const sameColumns = renderedWindow?.firstColumn === firstColumn && renderedWindow.lastColumn === lastColumn;
    if (!force && sameColumns && renderedWindow.firstRow === firstRow && renderedWindow.lastRow === lastRow) {
        sizeSplitMerges(scroll);
        return;
    }
    if (force) {
        renderedRows.clear();
        rows.replaceChildren();
    }
    renderedWindow = { firstRow, lastRow, firstColumn, lastColumn, crossings: [] };
    const visibleRows = new Map();
    const columns = [];
    for (let column = 0; column <= lastColumn; column++) {
        if ((column < frozenColumns || column >= firstColumn) && widthOf(column)) columns.push(column);
    }
    // Jump over both the scrolled gap and hidden runs, including inside large freezes.
    for (const [first, last] of [[0, frozenRows - 1], [firstRow, lastRow]]) {
        for (let row = first; row <= last; row++) {
            if (!heightOf(row)) row = indexAt(rowOffsets, topOf(row));
            if (row <= last && heightOf(row)) visibleRows.set(row, { merges: [], covering: [], header: true });
        }
    }
    // One pass supplies both the anchors and covered spans for the two visible bands.
    const rowIndexes = [...visibleRows.keys()];
    for (const merge of model.sheet.merges) {
        const { anchor, bottom, right } = merge;
        const { row, column } = anchor;
        if (row > lastRow || (row >= frozenRows && bottom < firstRow) ||
            column > lastColumn || (column >= frozenColumns && right < firstColumn) ||
            !cellVisible(anchor, merge)) continue;
        if (!visibleRows.has(row)) visibleRows.set(row, { merges: [], header: false });
        visibleRows.get(row).merges.push(merge);
        if ((row < frozenRows && bottom >= frozenRows) || (column < frozenColumns && right >= frozenColumns))
            renderedWindow.crossings.push(merge);
        for (const index of rowIndexes) {
            if (index > bottom) break;
            if (index >= row) visibleRows.get(index).covering.push(merge);
        }
    }
    for (const [row, rendered] of renderedRows) {
        if (visibleRows.has(row)) continue;
        rendered.node.remove();
        renderedRows.delete(row);
    }
    let next = rows.firstElementChild;
    for (const [row, band] of [...visibleRows].sort(([first], [second]) => first - second)) {
        const rendered = renderRow(row, band, columns, sameColumns);
        if (rendered.node !== next) rows.insertBefore(rendered.node, next);
        next = rendered.node.nextElementSibling;
    }
    paintGridlines(true);
    sizeSplitMerges(scroll);
    updateActiveDescendant();
}

function renderRow(row, { header: showHeader, merges, covering }, columns, sameColumns) {
    let rendered = renderedRows.get(row);
    if (!rendered) {
        const node = gridItem('sheet-row', 'row');
        node.classList.toggle('frozen-row', topOf(row) < topOf(frozenRows));
        if (row < frozenRows && topOf(row + 1) === topOf(frozenRows)) node.classList.add('freeze-bottom');
        node.style.top = topOf(row) + 'px';
        node.style.height = heightOf(row) + 'px';
        node.setAttribute('aria-rowindex', row + 2);
        rendered = { row, node, cells: new Map(), tablePaint: tablePaintForRow(row) };
        renderedRows.set(row, rendered);
    }
    const { node, cells, header, merges: previousMerges } = rendered;
    if (sameColumns && Boolean(header) === showHeader && previousMerges?.length === merges.length &&
        merges.every((merge, index) => previousMerges[index] === merge)) return rendered;
    rendered.merges = merges;
    if (showHeader && !header) {
        const number = axisHeader('row', row);
        number.dataset.row = row;
        number.setAttribute('aria-colindex', '1');
        number.classList.toggle('selected', row >= paintedRange.top && row <= paintedRange.bottom);
        node.prepend(number);
        rendered.header = number;
    } else if (!showHeader && header) {
        header.remove();
        rendered.header = undefined;
    }
    const visibleCells = new Map(merges.map(merge => [merge.anchor.column, merge]));
    if (showHeader) {
        for (const column of columns) {
            if (!covering.some(({ anchor, right }) => column >= anchor.column && column <= right))
                visibleCells.set(column, null);
        }
    }
    for (const [column, cell] of cells) {
        if (visibleCells.has(column)) continue;
        cell.remove();
        cells.delete(column);
    }
    let next = rendered.header ? rendered.header.nextElementSibling : node.firstElementChild;
    for (const [column, merge] of [...visibleCells].sort(([first], [second]) => first - second)) {
        let cell = cells.get(column);
        if (!cell) {
            cell = renderCell(row, column, merge?.bottom ?? row, merge?.right ?? column);
            cells.set(column, cell);
        }
        if (cell !== next) node.insertBefore(cell, next);
        next = cell.nextElementSibling;
    }
    paintRowLabels(rendered);
    return rendered;
}

function renderCell(row, column, bottom, right) {
    const cellAddress = address({ row, column });
    const appearance = appearanceAt(cellAddress, row, column);
    const cell = gridItem('cell', 'gridcell');
    const label = gridItem('cell-label', 'presentation');
    cell.append(label);
    cell.id = cellId(cellAddress);
    if (hasFilterArrow(row, column)) {
        label.style.marginRight = filterArrowWidth + 'px';
        cell.append(filterArrow(column));
    }
    if (leftOf(column) < leftOf(frozenColumns)) {
        cell.classList.add('frozen-column');
        if (leftOf(right + 1) === leftOf(frozenColumns)) cell.classList.add('freeze-right');
    }
    cell.dataset.row = row;
    cell.dataset.column = column;
    cell.style.left = leftOf(column) + 'px';
    cell.style.width = leftOf(right + 1) - leftOf(column) + 'px';
    cell.style.height = topOf(bottom + 1) - topOf(row) + 'px';
    cell.setAttribute('aria-colindex', column + 2);
    const link = model.sheet.internalLinks.get(cellAddress);
    if (link) {
        cell.classList.add('internal-link');
        cell.setAttribute('aria-keyshortcuts', internalLinkKeys(link));
    } else if (model.sheet.links.has(cellAddress)) {
        cell.classList.add('external-link');
        cell.setAttribute('aria-keyshortcuts', linkShortcut().aria);
    }
    if (model.sheet.notes.has(cellAddress)) {
        cell.classList.add('has-note');
        const note = document.createElement('button');
        note.type = 'button';
        note.className = 'note-corner';
        note.tabIndex = -1;
        note.title = 'Open note in ' + cellAddress;
        note.setAttribute('aria-label', note.title);
        note.setAttribute('aria-haspopup', 'dialog');
        note.setAttribute('aria-controls', 'structure-dialog');
        cell.append(note);
        cell.setAttribute('aria-keyshortcuts', [cell.getAttribute('aria-keyshortcuts'), 'Shift+F2'].filter(Boolean).join(' '));
    }
    if (row !== bottom) cell.setAttribute('aria-rowspan', bottom - row + 1);
    if (column !== right) cell.setAttribute('aria-colspan', right - column + 1);
    if (readOnlyCell(model.sheet, cellAddress) && !canRenameHeader(model.sheet, cellAddress)) {
        cell.classList.add('read-only');
        cell.setAttribute('aria-readonly', 'true');
    }
    const inputs = inputColumns?.[column];
    if (inputColumns ? inputs && inputRow(inputs, row, 1) === row
        : !cell.hasAttribute('aria-readonly') && validationAt(model.sheet, cellAddress))
        cell.classList.add('validated-input');
    updateCellContent(cell, label, cellAddress, appearance, row, column);
    const rightEdge = right !== column && appearanceAt(address({ row, column: right }), row, right)?.right;
    const bottomEdge = bottom !== row && appearanceAt(address({ row: bottom, column }), bottom, column)?.bottom;
    if (rightEdge) cell.style.borderRight = rightEdge;
    if (bottomEdge) cell.style.borderBottom = bottomEdge;
    setCellSelected(cell, cellInRange(cell, row, column, paintedRange));
    cell.classList.toggle('active', row === paintedActive.row && column === paintedActive.column);
    cell.classList.toggle('match', matches.has(row * columnCount + column));
    return cell;
}

// A chart is a floating rectangle, so reveal its whole plot in the space
// left by the inspector and frozen panes. Keep the near edge for large plots.
export function revealChart(chart, force = false) {
    if (!chart?.offsetWidth) return renderGrid(force);
    const resized = sizePanes();
    function scroll(start, length, current, viewport, frozen) {
        const margin = Math.min(8, Math.max(0, Math.floor((viewport - frozen - length) / 2)));
        return Math.max(0, Math.min(start - frozen - margin, Math.max(current, start + length + margin - viewport)));
    }
    grid.scrollLeft = scroll(chart.offsetLeft, chart.offsetWidth, grid.scrollLeft, grid.clientWidth, leftOf(frozenColumns));
    grid.scrollTop = scroll(chart.offsetTop, chart.offsetHeight, grid.scrollTop, grid.clientHeight, topOf(frozenRows));
    renderGrid(force || resized);
}

export function reveal({ row, column }, force = false) {
    const merge = mergeAt({ row, column });
    const left = leftOf(column);
    const top = topOf(row);
    const right = leftOf((merge?.right ?? column) + 1);
    const bottom = topOf((merge?.bottom ?? row) + 1);
    if (column >= frozenColumns) {
        const start = left - leftOf(frozenColumns);
        if (start < grid.scrollLeft) grid.scrollLeft = start;
        else if (right > grid.scrollLeft + grid.clientWidth) grid.scrollLeft = Math.min(start, right - grid.clientWidth);
    }
    if (row >= frozenRows) {
        const start = top - topOf(frozenRows);
        if (start < grid.scrollTop) grid.scrollTop = start;
        else if (bottom > grid.scrollTop + grid.clientHeight) grid.scrollTop = Math.min(start, bottom - grid.clientHeight);
    }
    renderGrid(force);
}
