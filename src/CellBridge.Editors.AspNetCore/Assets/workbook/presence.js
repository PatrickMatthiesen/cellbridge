import { worksheetDialogOpen } from './actions.js';
import { columnCount, rangeLabel, rowCount } from './addresses.js';
import { element, grid, sheetNameForm } from './elements.js';
import {
    columnOffsets, frozenColumns, frozenRows, hasVisibleSelection, indexAt, projectBox, rangeBox, rowOffsets
} from './geometry.js';
import { paintedRange, reveal } from './render.js';
import { switchToSheet } from './sheets.js';
import { authoring, cursor, gesture, inputState, model } from './state.js';

function read() {
    if (grid.hidden || cursor.selectedChart || !paintedRange || !hasVisibleSelection()) return null;
    const sheet = model.workbook.sheets.indexOf(model.sheet);
    if (sheet < 0) return null;
    // The painted bounds include merged corners and exact named ranges, even off screen.
    const { top: row, left: column, bottom: endRow, right: endColumn } = paintedRange;
    return row === endRow && column === endColumn
        ? { sheet, row, column } : { sheet, row, column, endRow, endColumn };
}

function resolve(location) {
    if (!Number.isInteger(location?.sheet)) return;
    const sheet = model.workbook?.sheets[location.sheet];
    if (!sheet) return;
    const { row, column, endRow = row, endColumn = column } = location;
    if ((location.endRow === undefined) !== (location.endColumn === undefined) ||
        ![row, column, endRow, endColumn].every(Number.isInteger) ||
        row < 0 || column < 0 || endRow < row || endColumn < column ||
        endRow >= rowCount || endColumn >= columnCount) return;
    return { sheet, top: row, left: column, bottom: endRow, right: endColumn };
}

function describe(location) {
    const range = resolve(location);
    return range ? range.sheet.name + '!' + rangeLabel(range) : '';
}

function markers(location) {
    const range = resolve(location);
    if (!range || range.sheet !== model.sheet || grid.hidden) return [];
    // Project the whole rectangle just like the local selection. Its corners need
    // not be in the DOM, and a range crossing a freeze stays contiguous.
    const box = rangeBox(range);
    const { x, y } = projectBox(box, grid);
    const viewport = grid.getBoundingClientRect();
    const originX = viewport.left + grid.clientLeft;
    const originY = viewport.top + grid.clientTop;
    const left = originX + x.start - grid.scrollLeft;
    const top = originY + y.start - grid.scrollTop;
    const rect = { left, top, right: left + x.size, bottom: top + y.size };
    const paneLeft = columnOffsets[frozenColumns];
    const paneTop = rowOffsets[frozenRows];
    const clip = {
        left: originX + (box.left < paneLeft ? columnOffsets[0] : paneLeft),
        top: originY + (box.top < paneTop ? rowOffsets[0] : paneTop),
        right: originX + grid.clientWidth, bottom: originY + grid.clientHeight
    };
    if (Math.max(left, clip.left) >= Math.min(rect.right, clip.right) ||
        Math.max(top, clip.top) >= Math.min(rect.bottom, clip.bottom)) return [];
    return [{ kind: 'range', rect, clip }];
}

function hasSize(first, last, sizes, fallback) {
    for (let index = first + 1; index <= last + 1; index++) {
        if ((sizes?.[index] ?? fallback) !== 0) return true;
    }
    return false;
}

function jump(location) {
    const range = resolve(location);
    if (!range || grid.hidden || !grid.clientWidth || !grid.clientHeight) return 'This worksheet location is unavailable.';
    if (inputState.edit) return 'Finish editing the cell first.';
    if (authoring.applying || worksheetDialogOpen() || !sheetNameForm.hidden ||
        gesture.dragging || gesture.fillDrag || gesture.chartDrag || gesture.axisResize) {
        return 'Finish the current worksheet action first.';
    }
    const hidden = 'This range is hidden in your view.';
    if (range.sheet !== model.sheet) {
        // Check before switching so an unavailable target cannot clear the current filter view.
        const layout = range.sheet.layout;
        if (!hasSize(range.top, range.bottom, layout?.rowHeights, layout?.defaultRowHeight) ||
            !hasSize(range.left, range.right, layout?.columnWidths, layout?.defaultColumnWidth)) return hidden;
        switchToSheet(range.sheet.name);
    }
    const box = rangeBox(range);
    if (!box.width || !box.height) return hidden;
    // Equal offsets skip hidden or filtered runs at the start without selecting a cell.
    reveal({ row: indexAt(rowOffsets, box.top), column: indexAt(columnOffsets, box.left) });
    return true;
}

function observe(notify) {
    const changes = new MutationObserver(() => notify());
    changes.observe(element('selection'), { attributeFilter: ['style', 'hidden'] });
    changes.observe(element('sheet'), { attributeFilter: ['style'] });
    changes.observe(grid, { attributeFilter: ['aria-label', 'hidden', 'data-editing-cell'] });
    const resize = window.ResizeObserver && new ResizeObserver(() => notify());
    resize?.observe(grid);
    return () => {
        changes.disconnect();
        resize?.disconnect();
    };
}

export const workbookPresence = { read, describe, markers, jump, observe };
