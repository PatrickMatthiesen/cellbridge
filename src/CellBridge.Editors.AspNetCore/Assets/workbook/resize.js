import {
    canHideRange, canOpenWorksheetAction, canResizeAxis, filterArrowWidth, hasFilterArrow
} from './actions.js';
import { address, columnCount, columnName, parseAddress, rangeAddress, rowCount } from './addresses.js';
import { updateControls, updateValueBar } from './controls.js';
import { cellDisplay } from './display.js';
import { dirty, draftEntry, editChanged, setNotice, updateNotice } from './draft.js';
import { editor, grid } from './elements.js';
import { conditionalRangeContains, mergeAt, populatedPositions } from './entries.js';
import { formattedValue, generalNumber } from './format.js';
import { finishEdit } from './formulas.js';
import {
    activeBox, baseFont, cellTextContext, columnDigitWidth, columnOffsets, columnPixels, columnsAt100,
    displayedSizes, frozenColumns, frozenRows, gridFontFamily, heightOf, leftOf, maximumAxisSize, placeBox,
    rowOffsets, rowPixels, rowsAt100, savedSizes, topOf, widthOf, zoom
} from './geometry.js';
import { cancelAxisResize, resizeLabel, resizePreview, sizeSheet } from './grid-view.js';
import { appearanceAt, applyBorders, applyTextFormat, fontFamily, measureFont } from './paint.js';
import { positionReferences, renderGrid, renderSelection } from './render.js';
import { changesAfterSave, dimensionsAfterSave, fitsSaveRequest } from './requests.js';
import { formulaHelp, session } from './session.js';
import { cursor, edits, gesture, inputState, model, redo, submission, undo } from './state.js';

let commands;

// Resizing does not need to end an edit or flush a half-written formula.
// Keep the native size (including an inherited default) for local Undo.
export function changeDimensions(changes, undoing = false) {
    const next = new Map(edits.dimensions);
    for (const { axis, index, size, previous } of changes) {
        const sheet = model.sheet.name;
        const key = JSON.stringify([sheet, axis, index]);
        const target = undoing ? previous : size;
        if (target === (savedSizes(model.sheet, axis)?.[index] ?? null)) next.delete(key);
        else next.set(key, { sheet, axis, index, size: target });
    }
    if (!fitsSaveRequest(edits.pending, model.workbook, undefined, next) ||
        (submission.changes && !fitsSaveRequest(changesAfterSave(edits.pending), model.workbook, submission.changes,
            dimensionsAfterSave(next)))) {
        setNotice('Resize fewer rows or columns, or save your pending changes first.');
        return false;
    }
    edits.dimensions = next;
    if (!edits.dimensions.size && !edits.pending.size && !submission.conflictRequiresReload) submission.error = '';
    sizeSheet();
    renderSelection(true);
    // The visible range can stay the same even though every cell after
    // the divider moved. Refresh its geometry before fitting the labels.
    renderGrid(true);
    if (inputState.edit?.input === editor) placeBox(editor, activeBox());
    updateValueBar();
    formulaHelp?.resize();
    if (frozenRows || frozenColumns) positionReferences();
    return true;
}

export function recordDimensions(axis, first, last, size) {
    const sizes = displayedSizes(axis);
    const resized = [];
    for (let index = first + 1; index <= last + 1; index++) {
        const previous = sizes?.[index] ?? null;
        if (previous !== size && previous !== 0) resized.push({ axis, index, previous, size });
    }
    if (!resized.length) return true;
    if (!changeDimensions(resized)) return false;
    undo.push({ sheet: model.sheet.name, changes: [], resized });
    redo.length = 0;
    updateNotice();
    updateControls();
    session.changed();
    return true;
}

function axisScroll(axis, index) {
    if (axis === 'row') return index < frozenRows ? 0 : grid.scrollTop;
    return index < frozenColumns ? 0 : grid.scrollLeft;
}

export function startAxisResize(event, axis, index) {
    if (event.button !== 0 || !event.isPrimary || gesture.axisResize || !canResizeAxis()) return;
    const isRow = axis === 'row';
    const pixels = isRow ? heightOf(index) : widthOf(index);
    if (pixels <= 0) return;
    event.preventDefault();
    // The grid survives when scrolling replaces the header that started the drag.
    try {
        grid.setPointerCapture(event.pointerId);
    } catch {
        return;
    }
    const position = { row: cursor.active.row, column: cursor.active.column, [axis]: index };
    const coordinate = isRow ? event.clientY : event.clientX;
    gesture.axisResize = {
        axis, index, position, pointerId: event.pointerId, pixels, origin: coordinate, coordinate,
        scroll: axisScroll(axis, index)
    };
    grid.dataset.axisResize = axis;
}

function axisSize(axis, unscaled) {
    // Round column widths up to keep the pixel when columnPixels rounds down.
    const requested = axis === 'row' ? Math.round(unscaled * 3 / 4 * 100) / 100
        : Math.ceil(Math.round(unscaled) * 100 / columnDigitWidth) / 100;
    return Math.min(maximumAxisSize[axis], Math.max(0, requested));
}

function axisResizeProposal() {
    const { axis, index, origin, coordinate, scroll, pixels } = gesture.axisResize;
    if (Math.abs(coordinate - origin) < 3) return;
    const isRow = axis === 'row';
    const scale = zoom / 100;
    const scrollOffset = axisScroll(axis, index);
    const unscaled = (pixels + coordinate - origin + scrollOffset - scroll) / scale;
    const size = axisSize(axis, unscaled);
    const displayPixels = Math.round((isRow ? rowPixels(size) : columnPixels(size)) * scale);
    if (displayPixels === pixels) return;
    const start = isRow ? topOf(index) : leftOf(index);
    return { size, divider: start + displayPixels - scrollOffset };
}

function paintAxisResize() {
    const proposal = axisResizeProposal();
    resizePreview.hidden = !proposal;
    if (!proposal) return;
    const { left, top } = grid.getBoundingClientRect();
    const isRow = gesture.axisResize.axis === 'row';
    resizePreview.dataset.axis = gesture.axisResize.axis;
    resizePreview.style.left = left + grid.clientLeft + 'px';
    resizePreview.style.top = top + grid.clientTop + 'px';
    resizePreview.style.width = grid.clientWidth + 'px';
    resizePreview.style.height = grid.clientHeight + 'px';
    resizePreview.style.setProperty('--resize-divider', proposal.divider + 'px');
    resizeLabel.textContent = isRow ? 'Row ' + (gesture.axisResize.index + 1) + ' · ' + proposal.size + ' pt'
        : 'Column ' + columnName(gesture.axisResize.index) + ' · ' + proposal.size + ' characters';
}

export function keepSizeWithEdits(size) {
    return size > 0 && (inputState.edit || dirty() || cursor.filterView || session.saveBlock || session.recoveryMessage || submission.conflictRequiresReload);
}

function resizeAxis(axis, position, size) {
    if (keepSizeWithEdits(size)) {
        recordDimensions(axis, position[axis], position[axis], size);
        return;
    }
    void commands.runStructure({
        kind: axis === 'row' ? 'rowHeight' : 'columnWidth', sheet: model.sheet.name,
        range: address(position), size
    });
}

export function autoFitAxis(axis, index) {
    if (!canResizeAxis() || gesture.axisResize) return;
    const isRow = axis === 'row';
    const original = isRow ? rowsAt100 : columnsAt100;
    const pixels = original[index + 1] - original[index];
    if (!pixels) return;
    const layout = model.sheet.layout;
    const measured = isRow ? fitRowHeight(index) : fitColumnWidth(index);
    const fallback = isRow ? rowPixels(layout?.defaultRowHeight ?? 15) : columnPixels(layout?.defaultColumnWidth ?? 64 / 7);
    const size = axisSize(axis, measured || fallback);
    if (size && Math.round(isRow ? rowPixels(size) : columnPixels(size)) !== pixels) {
        resizeAxis(axis, { ...cursor.active, [axis]: index }, size);
    }
}

// Include a draft even when the cell was empty before editing. Measuring
// it must not commit the edit or start a formula preview.
function* fitPositions(range) {
    const key = inputState.edit?.sheet === model.sheet.name && editChanged() ? inputState.edit.address : null;
    if (key) {
        const { row, column } = parseAddress(key);
        if (conditionalRangeContains(range, row, column)) yield { key, row, column, draft: draftEntry() };
    }
    for (const position of populatedPositions(range)) if (position.key !== key) yield position;
}

// Measure the full formatted value, before clipping, spill or ### substitution.
// A row or column can include populated cells well outside the virtual viewport.
function* fitCells(range) {
    for (const { key, row, column, draft } of fitPositions(range)) {
        if (!widthOf(column) || !heightOf(row) || mergeAt({ row, column })) continue;
        const appearance = appearanceAt(key, row, column);
        const display = draft ? { raw: draft.value, numeric: draft.numeric,
            format: draft.format ?? inputState.edit.original.format } : cellDisplay(model.sheet, key);
        const { format, numeric, raw } = display;
        const text = numeric && format.numberFormat === 'general' ? generalNumber(Number(raw), 15)
            : formattedValue(display, model.sheet.date1904, appearance?.numberCode).text;
        if (!text) continue;
        const header = model.sheet.styledTables.some(table => table.header && row === table.top &&
            column >= table.left && column <= table.right);
        const bold = format.bold || header && !format.explicitNotBold;
        yield { column, text, format, appearance, bold, arrow: hasFilterArrow(row, column) };
    }
}

function fitColumnWidth(column) {
    if (!cellTextContext) return;
    let width = 0;
    const range = { top: 0, bottom: rowCount - 1, left: column, right: column };
    for (const { text, format, appearance, bold, arrow } of fitCells(range)) {
        const size = format.fontSize || model.sheet.defaultFormat.fontSize;
        const measure = measureFont(format.italic ? 'italic' : 'normal', bold ? 'bold' : 'normal',
            size ? size + 'pt' : baseFont + 'px', fontFamily(format) || gridFontFamily);
        const padding = (format.indent ? 3 + format.indent * 3 * measure('0') : 6) + (arrow ? filterArrowWidth : 0);
        const borders = (parseFloat(appearance?.left) || 0) + (parseFloat(appearance?.right) || 1);
        for (const line of text.split(/\r\n?|\n/)) {
            width = Math.max(width, measure(line.replaceAll('\t', '        ')) + padding + borders + 2);
        }
        if (width >= columnPixels(maximumAxisSize.column)) break;
    }
    return Math.ceil(width);
}

function fitRowHeight(row) {
    // Let the browser wrap all the labels at their saved widths in one layout pass.
    const probe = document.createElement('div');
    probe.className = 'axis-fit-row';
    probe.setAttribute('aria-hidden', 'true');
    const range = { top: row, bottom: row, left: 0, right: columnCount - 1 };
    for (const { column, text, format, appearance, bold, arrow } of fitCells(range)) {
        const cell = document.createElement('div');
        cell.className = 'cell';
        cell.style.width = columnsAt100[column + 1] - columnsAt100[column] + 'px';
        if (bold) cell.style.fontWeight = 'bold';
        if (format.italic) cell.style.fontStyle = 'italic';
        const label = document.createElement('span');
        label.className = 'cell-label';
        if (arrow) label.style.marginRight = filterArrowWidth + 'px';
        label.textContent = text;
        applyTextFormat(cell, label, format, 100);
        applyBorders(cell, appearance);
        cell.append(label);
        probe.append(cell);
    }
    if (!probe.childElementCount) return;
    document.body.append(probe);
    const height = probe.getBoundingClientRect().height;
    probe.remove();
    return Math.ceil(height) + 2;
}

export function setAxisVisibility(axis, type, start, end) {
    if (!canOpenWorksheetAction() || !finishEdit()) return;
    const row = axis === 'row';
    const offsets = row ? rowOffsets : columnOffsets;
    if (type === 'hide' && !canHideRange(offsets, start, end)) return;
    const range = rangeAddress({ ...cursor.active, [axis]: start }, { ...cursor.active, [axis]: end });
    void commands.runStructure({ kind: row ? 'rowHeight' : 'columnWidth', sheet: model.sheet.name, range, type });
}

export function bindAxisResize(handlers) {
    commands = handlers;
    grid.addEventListener('pointermove', event => {
        if (event.pointerId !== gesture.axisResize?.pointerId) return;
        if (!(event.buttons & 1) || !canResizeAxis()) {
            cancelAxisResize();
            return;
        }
        gesture.axisResize.coordinate = gesture.axisResize.axis === 'row' ? event.clientY : event.clientX;
        paintAxisResize();
    });
    grid.addEventListener('pointerup', event => {
        if (event.pointerId !== gesture.axisResize?.pointerId) return;
        const { axis, position } = gesture.axisResize;
        gesture.axisResize.coordinate = axis === 'row' ? event.clientY : event.clientX;
        const proposal = canResizeAxis() && axisResizeProposal();
        cancelAxisResize();
        if (proposal) resizeAxis(axis, position, proposal.size);
    });

    grid.addEventListener('pointercancel', event => {
        if (event.pointerId === gesture.axisResize?.pointerId) cancelAxisResize();
    });
    grid.addEventListener('lostpointercapture', event => {
        if (event.target === grid && event.pointerId === gesture.axisResize?.pointerId) cancelAxisResize();
    });
    grid.addEventListener('scroll', () => {
        if (gesture.axisResize) paintAxisResize();
    }, { passive: true });
    document.addEventListener('focusout', cancelAxisResize);
    window.addEventListener('blur', cancelAxisResize);
    document.addEventListener('keydown', event => {
        if (!gesture.axisResize || event.key !== 'Escape') return;
        event.preventDefault();
        event.stopPropagation();
        cancelAxisResize();
    }, { capture: true });
}
