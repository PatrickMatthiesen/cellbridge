import { worksheetDialogOpen } from './actions.js';
import { address, columnCount, gridRange, rowCount } from './addresses.js';
import { record } from './cells.js';
import { cellDisplay } from './display.js';
import { setNotice } from './draft.js';
import { autoSumButton, fillDown, fillHandle, fillPreview, fillRight, grid, pasteToolsButton } from './elements.js';
import { entryAt, readOnlyCell, selectedAddresses } from './entries.js';
import { finishSelectionEdit } from './formulas.js';
import {
    bounds, cellVisible, columnOffsets, frozenColumns, frozenRows, headerWidth, headingHeight, heightOf,
    indexAt, leftOf, placeRange, positionVisible, rowOffsets, sheetCoordinate, topOf, widthOf
} from './geometry.js';
import { cellLengthLimit, changeLimit, requestLimitMessage } from './limits.js';
import { cancelFillDrag, finishDrag, select, setExtending, showSelection } from './selection.js';
import { session } from './session.js';
import { shiftedFormula } from './shift-formula.js';
import { authoring, cursor, gesture, inputState, model, submission } from './state.js';

let fillClickPointer;

export function fillSelection(down) {
    if ((down ? fillDown : fillRight).disabled || worksheetDialogOpen() || !finishSelectionEdit()) return;
    const range = bounds();
    if (down ? range.top === range.bottom : range.left === range.right) return;
    const source = down ? { ...range, bottom: range.top } : { ...range, right: range.left };
    const target = down ? { ...range, top: range.top + 1 } : { ...range, left: range.left + 1 };
    setNotice();
    const error = fillGeometryError(source) || fillReadOnlyError(source) || fillTargetError(target);
    if (error) setNotice(error);
    else if (record(fillChanges(source, target))) grid.focus({ preventScroll: true });
}

function fillGeometryError({ top, bottom, left, right }) {
    const hasHidden = (start, end, size) => {
        for (let index = start; index <= end; index++) {
            if (!size(index)) return true;
        }
        return false;
    };
    if (hasHidden(top, bottom, heightOf) || hasHidden(left, right, widthOf))
        return 'The fill range includes hidden rows or columns. Nothing was filled.';
    if (model.sheet.merges.some(merge => merge.anchor.row <= bottom && merge.bottom >= top &&
        merge.anchor.column <= right && merge.right >= left))
        return 'The fill range includes merged cells. Nothing was filled.';
}

function fillReadOnlyError(range) {
    for (const cellAddress of selectedAddresses(range)) {
        if (readOnlyCell(model.sheet, cellAddress))
            return 'The selection includes read-only cell ' + cellAddress + '. Nothing was filled.';
    }
}

function fillTargetError(range) {
    const { top, bottom, left, right } = range;
    if ((bottom - top + 1) * (right - left + 1) > changeLimit) return requestLimitMessage;
    return fillGeometryError(range) || fillReadOnlyError(range);
}

function* fillChanges(source, targetRange) {
    const height = source.bottom - source.top + 1;
    const width = source.right - source.left + 1;
    const repeat = (index, start, size) => start + ((index - start) % size + size) % size;
    for (let row = targetRange.top; row <= targetRange.bottom; row++) {
        for (let column = targetRange.left; column <= targetRange.right; column++) {
            const target = address({ row, column });
            const sourceRow = repeat(row, source.top, height);
            const sourceColumn = repeat(column, source.left, width);
            const entry = entryAt(model.sheet, address({ row: sourceRow, column: sourceColumn }));
            const value = entry.formula ? shiftedFormula(entry.value, row - sourceRow, column - sourceColumn) : entry.value;
            if (value === null || value.length > cellLengthLimit) {
                setNotice('Cannot fill ' + target +
                    (value === null ? '. Check the formula syntax and keep references within ' + gridRange + '.'
                        : '. A cell can contain up to 32,767 characters.') + ' Nothing was filled.');
                yield null;
                return;
            }
            const { formula, numeric, literalType } = entry;
            yield { address: target, entry: { value, formula, numeric, literalType } };
        }
    }
}

function canDragFill() {
    return !fillHandle.hidden && !worksheetDialogOpen() && !authoring.applying &&
        !submission.conflictRequiresReload && !session.recoveryMessage;
}

function startFillDrag(event) {
    if (gesture.fillDrag || event.button !== 0 || !event.isPrimary) return;
    fillClickPointer = undefined;
    if (event.target !== fillHandle) return;
    event.preventDefault();
    fillClickPointer = event.pointerId;
    if (!canDragFill()) return;
    const source = bounds();
    const error = fillGeometryError(source);
    if (error) {
        setNotice(error);
        return;
    }
    try {
        grid.setPointerCapture(event.pointerId);
    } catch {
        return;
    }
    finishDrag();
    gesture.pressedLink = undefined;
    inputState.leaveGrid = false;
    setExtending(false);
    grid.focus({ preventScroll: true });
    gesture.fillDrag = {
        worksheet: model.sheet, pointerId: event.pointerId, source,
        startX: event.clientX, startY: event.clientY
    };
    grid.classList.add('is-filling');
}

function fillViewport() {
    const rect = grid.getBoundingClientRect();
    const left = rect.left + grid.clientLeft;
    const top = rect.top + grid.clientTop;
    return { left, top, right: left + grid.clientWidth, bottom: top + grid.clientHeight };
}

function updateFillPreview() {
    const drag = gesture.fillDrag;
    if (!drag?.moved) return;
    const { source, x, y } = drag;
    const viewport = fillViewport();
    const sheetX = sheetCoordinate(x - viewport.left, columnOffsets, frozenColumns, grid.scrollLeft, grid.clientWidth);
    const sheetY = sheetCoordinate(y - viewport.top, rowOffsets, frozenRows, grid.scrollTop, grid.clientHeight);
    const column = indexAt(columnOffsets, sheetX);
    const row = indexAt(rowOffsets, sheetY);
    const outsideRows = row < source.top || row > source.bottom;
    const outsideColumns = column < source.left || column > source.right;
    if (!outsideRows && !outsideColumns) drag.axis = undefined;
    if (!drag.axis && (outsideRows || outsideColumns)) {
        const vertical = outsideRows ? Math.max(topOf(source.top) - sheetY, sheetY - topOf(source.bottom + 1)) : -Infinity;
        const horizontal = outsideColumns ? Math.max(leftOf(source.left) - sheetX, sheetX - leftOf(source.right + 1)) : -Infinity;
        drag.axis = vertical >= horizontal ? 'row' : 'column';
    }
    let target;
    if (drag.axis === 'row' && outsideRows) {
        target = row < source.top ? { ...source, top: row, bottom: source.top - 1 }
            : { ...source, top: source.bottom + 1, bottom: row };
    } else if (drag.axis === 'column' && outsideColumns) {
        target = column < source.left ? { ...source, left: column, right: source.left - 1 }
            : { ...source, left: source.right + 1, right: column };
    }
    if (target && drag.target && ['top', 'left', 'bottom', 'right'].every(edge => target[edge] === drag.target[edge])) return;
    drag.target = target;
    drag.error = target && fillTargetError(target);
    fillPreview.hidden = !target;
    if (target) {
        placeRange(fillPreview, target);
        fillPreview.toggleAttribute('data-blocked', Boolean(drag.error));
    }
}

function scheduleFillScroll() {
    const drag = gesture.fillDrag;
    if (!drag?.moved || drag.frame != null) return;
    const viewport = fillViewport();
    const edgeStep = (point, start, end) => {
        const margin = Math.min(24, (end - start) / 3);
        if (point < start + margin) return -Math.min(24, Math.ceil(start + margin - point));
        if (point > end - margin) return Math.min(24, Math.ceil(point - end + margin));
        return 0;
    };
    const scrollX = drag.axis !== 'row' && edgeStep(drag.x, viewport.left + headerWidth, viewport.right);
    const scrollY = drag.axis !== 'column' && edgeStep(drag.y, viewport.top + headingHeight, viewport.bottom);
    if (!scrollX && !scrollY) return;
    drag.frame = requestAnimationFrame(() => {
        drag.frame = undefined;
        const { scrollLeft, scrollTop } = grid;
        grid.scrollLeft = Math.max(0, Math.min(scrollLeft + scrollX, leftOf(columnCount) - grid.clientWidth));
        grid.scrollTop = Math.max(0, Math.min(scrollTop + scrollY, topOf(rowCount) - grid.clientHeight));
        if (grid.scrollLeft === scrollLeft && grid.scrollTop === scrollTop) return;
        updateFillPreview();
        scheduleFillScroll();
    });
}

function trackFillDrag(event) {
    const drag = gesture.fillDrag;
    drag.x = event.clientX;
    drag.y = event.clientY;
    drag.moved ||= Math.hypot(drag.x - drag.startX, drag.y - drag.startY) >= 4;
    updateFillPreview();
}

function autoSum() {
    if (autoSumButton.disabled || worksheetDialogOpen() || !finishSelectionEdit()) return;
    const { top, bottom, left, right } = bounds();
    const sums = [];
    if (top < bottom) {
        for (let column = left; column <= right; column++) {
            sums.push({
                target: { row: bottom + 1, column },
                first: { row: top, column },
                last: { row: bottom, column }
            });
        }
    } else if (left < right) {
        sums.push({ target: { row: top, column: right + 1 }, first: { row: top, column: left }, last: { row: top, column: right } });
    } else {
        const canSum = position => {
            const cellAddress = address(position);
            return cellDisplay(model.sheet, cellAddress).numeric || entryAt(model.sheet, cellAddress).formula;
        };
        let row = top;
        let column = left;
        while (row > 0 && canSum({ row: row - 1, column })) row--;
        if (row === top) {
            while (column > 0 && canSum({ row, column: column - 1 })) column--;
        }
        if (row === top && column === left) {
            setNotice('Select cells to sum, or select an empty cell below or to the right of your numbers.');
            return;
        }
        const last = row < top ? { row: top - 1, column } : { row, column: left - 1 };
        sums.push({ target: cursor.active, first: { row, column }, last });
    }
    const changes = [];
    if (cursor.filterView && [...cursor.filterView.hidden].some(row => row >= sums[0].first.row && row <= sums[0].last.row)) {
        setNotice('Clear the filter view before summing across hidden rows.');
        return;
    }
    for (const { target, first, last } of sums) {
        if (target.row >= rowCount || target.column >= columnCount) {
            setNotice('AutoSum needs a destination within ' + gridRange + '.');
            return;
        }
        const cellAddress = address(target);
        if (!positionVisible(target) || !cellVisible(target)) {
            setNotice('AutoSum needs a visible destination. Check ' + cellAddress + '.');
            return;
        }
        if (readOnlyCell(model.sheet, cellAddress) || entryAt(model.sheet, cellAddress).value !== '') {
            setNotice('AutoSum needs an empty, editable destination. Check ' + cellAddress + '.');
            return;
        }
        const value = '=SUM(' + address(first) + ':' + address(last) + ')';
        changes.push({ address: cellAddress, entry: { value, formula: true } });
    }
    setNotice();
    if (record(changes)) {
        select(sums[0].target);
        if (sums.length > 1) select(sums.at(-1).target, true);
        grid.focus({ preventScroll: true });
    }
}

export function bindFill() {
    grid.addEventListener('pointerdown', startFillDrag, true);
    grid.addEventListener('pointermove', event => {
        if (gesture.fillDrag?.pointerId !== event.pointerId) return;
        if (!(event.buttons & 1) || !canDragFill()) {
            cancelFillDrag(event);
            return;
        }
        trackFillDrag(event);
        scheduleFillScroll();
    });
    grid.addEventListener('pointerup', event => {
        if (gesture.fillDrag?.pointerId !== event.pointerId) return;
        trackFillDrag(event);
        const { source, target, error, worksheet } = gesture.fillDrag;
        cancelFillDrag(event);
        if (!target || worksheet !== model.sheet || !canDragFill()) return;
        setNotice(error);
        if (error || !record(fillChanges(source, target))) return;
        cursor.end = {
            row: Math.max(source.bottom, target.bottom),
            column: Math.max(source.right, target.right),
            rangeOrigin: { row: Math.min(source.top, target.top), column: Math.min(source.left, target.left) }
        };
        showSelection();
    });
    grid.addEventListener('pointercancel', cancelFillDrag);
    grid.addEventListener('lostpointercapture', event => {
        if (event.target === grid) cancelFillDrag(event);
    });
    grid.addEventListener('blur', cancelFillDrag);
    window.addEventListener('blur', cancelFillDrag);
    grid.addEventListener('scroll', updateFillPreview, { passive: true });
    grid.addEventListener('click', event => {
        // A gesture can lose capture before its synthesized click reaches the grid.
        const fromFill = fillClickPointer != null &&
            (event.pointerId === fillClickPointer || (event.pointerId == null && event.detail > 0));
        if (event.target !== fillHandle && !fromFill) return;
        event.preventDefault();
        event.stopImmediatePropagation();
    }, true);

    autoSumButton.addEventListener('click', autoSum);
    for (const button of [fillDown, fillRight]) {
        button.addEventListener('click', () => {
            pasteToolsButton.setAttribute('aria-expanded', 'false');
            fillSelection(button === fillDown);
        });
    }
}
