import { canOpenContextMenu, isContextMenuKey, worksheetActionAvailable, worksheetDialogOpen } from './actions.js';
import { address, positionFromCell, positionFromEvent } from './addresses.js';
import { chartTargets, occupiedChartRange } from './chart-model.js';
import { clearSelectionContents, openCellContextMenu } from './context-menu.js';
import { updateControls, updateValueBar } from './controls.js';
import { setNotice } from './draft.js';
import {
    cellChoices, chartLayer, editor, element, fillDown, fillRight, formatToggles, grid, hyperlinkButton, nameBox,
    formulaBar, nextInput, noteButton, showFormulaBar, tableCreateButton, toggleFormulaBar, toggleHeadings, valueBar
} from './elements.js';
import { readOnlySheet, validationAt } from './entries.js';
import { fillSelection } from './fill.js';
import { openFilter } from './filter.js';
import { openFind } from './find.js';
import { indexMatches } from './find-index.js';
import { toggleFormat } from './format-tools.js';
import {
    beginEdit, canPickReference, finishEdit, formulaOperand, isFormulaSheetControl, showFunctionPanel,
    startReferencePick, updateFormulaHelp, writePickedReference
} from './formulas.js';
import {
    baseFont, cellInRange, fitRangeZoom, frozenColumns, frozenRows, hasVisibleSelection, headingHeight,
    leftOf, nearestVisiblePosition, reconcileSelection, setZoomLevel, topOf, zoom
} from './geometry.js';
import { closeWorksheetContextMenu, sizeSheet } from './grid-view.js';
import { applyHistory } from './history.js';
import { inputColumns, positionCellChoices } from './inputs.js';
import { arrows, lastUsedCell, navigate } from './navigation.js';
import { renderedCell } from './paint.js';
import { paintedRange, renderGrid, renderSelection, reveal, revealChart } from './render.js';
import { autoFitAxis } from './resize.js';
import { cancelFillDrag, finishDrag, select } from './selection.js';
import { formulaHelp, session } from './session.js';
import { followInternalLink, inWorksheetTools } from './sheets.js';
import { cursor, gesture, inputState, model } from './state.js';
import { bindZoom } from '../editor-zoom.js';
import { openStructure } from './structure.js';

let frame;

function selectedChart() {
    return cursor.selectedChart && chartLayer.querySelector('.chart-selected');
}

function setZoom(percent) {
    if (!finishEdit()) return false;
    closeWorksheetContextMenu();
    cancelFillDrag();
    setZoomLevel(percent, toggleHeadings.checked);
    grid.classList.toggle('no-headings', !toggleHeadings.checked);
    grid.style.setProperty('--row-height', headingHeight + 'px');
    grid.style.setProperty('--cell-font', baseFont * zoom / 100 + 'px');
    sizeSheet();
    if (model.sheet) {
        reconcileSelection();
        indexMatches();
        renderSelection(true);
        const chart = selectedChart();
        if (chart) revealChart(chart, true);
        else reveal(cursor.active, true);
        updateValueBar();
    }
}

function fitScale() {
    if (!model.sheet || !grid.clientWidth || !grid.clientHeight) return zoom;
    let range = paintedRange;
    const target = chartTargets.get(selectedChart());
    if (target) {
        const { first, last } = occupiedChartRange(target.chart);
        range = { top: first.row, left: first.column, bottom: last.row, right: last.column };
    } else if (range.top === range.bottom && range.left === range.right) {
        const { row, column } = lastUsedCell();
        range = { top: 0, left: 0, bottom: row, right: column };
    }
    const slider = element('zoom-slider');
    return fitRangeZoom(range, Number(slider.min), Number(slider.max));
}

function scheduleRender() {
    if (frame) return;
    frame = requestAnimationFrame(() => {
        frame = 0;
        renderGrid();
        positionCellChoices();
        formulaHelp?.position();
    });
}

function activatesNote(event) {
    return event.button === 0 && event.target.closest('.note-corner') && !cursor.extending &&
        !event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey;
}

export function bindGridEvents() {
    let pressedNote;
    bindZoom(element('zoom'), value => setZoom(Number(value)), fitScale);
    element('zoom-fit').addEventListener('click', () => {
        if (!model.sheet || inputState.edit) return;
        const chart = selectedChart();
        if (chart) return revealChart(chart);
        const { top, left, bottom, right } = paintedRange;
        const selection = bottom > top || right > left;
        grid.scrollTop = selection ? Math.max(0, topOf(top) - topOf(frozenRows)) : 0;
        grid.scrollLeft = selection ? Math.max(0, leftOf(left) - leftOf(frozenColumns)) : 0;
    });
    toggleHeadings.addEventListener('change', () => {
        if (setZoom(zoom) === false) toggleHeadings.checked = !toggleHeadings.checked;
    });
    toggleFormulaBar.addEventListener('change', () => {
        if (!toggleFormulaBar.checked) {
            if (inputState.edit?.input === valueBar && !finishEdit()) return showFormulaBar();
            formulaHelp?.closePanel();
        }
        formulaBar.hidden = !toggleFormulaBar.checked;
    });

    grid.addEventListener('scroll', scheduleRender, { passive: true });
    new ResizeObserver(() => {
        const chart = selectedChart();
        if (chart) revealChart(chart);
        else {
            // Docking a pane can shrink the grid around a visible selection.
            if (renderedCell(cursor.active)) reveal(cursor.active);
            scheduleRender();
        }
    }).observe(grid);
    grid.addEventListener('pointerdown', event => {
        if (event.pointerType === 'mouse') return;
        inputState.referenceClick = false;
        const position = positionFromEvent(event);
        if (startReferencePick(event, position, event.pointerId)) {
            if (inputState.referenceDrag) grid.setPointerCapture?.(event.pointerId);
        } else if (inputState.edit?.composing && position) {
            event.preventDefault();
        }
    });
    grid.addEventListener('pointermove', event => {
        if (!inputState.referenceDrag || inputState.referenceDrag.pointerId !== event.pointerId) return;
        const target = document.elementFromPoint?.(event.clientX, event.clientY) ?? event.target;
        const position = grid.contains(target) && positionFromCell(target);
        if (position) writePickedReference(inputState.referenceDrag, position);
    });
    for (const type of ['pointerup', 'pointercancel', 'lostpointercapture']) {
        grid.addEventListener(type, event => {
            if (inputState.referenceDrag?.pointerId === event.pointerId) inputState.referenceDrag = undefined;
        });
    }
    grid.addEventListener('mousedown', event => {
        inputState.referenceClick = false;
        gesture.pressedLink = null;
        pressedNote = false;
        if (event.button === 2 && inputState.edit && event.target.closest('.cell, .row-header, .column-header, .workbook-chart')) {
            event.preventDefault();
        }
        const position = positionFromEvent(event);
        if (event.button !== 0 || !position) return;
        event.preventDefault();
        if (inputState.edit?.composing || startReferencePick(event, position)) return;
        // Select on click so the marker survives any redraw from committing an edit.
        if (activatesNote(event)) {
            pressedNote = true;
            return;
        }
        const viewedSheet = model.sheet.name;
        if (!event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey && !cursor.extending) {
            const link = model.sheet.internalLinks.get(address(position));
            if (link && (!inputState.edit || inputState.edit.sheet === viewedSheet)) gesture.pressedLink = { link, position, deferSelection: Boolean(inputState.edit) };
        }
        // Committing a draft redraws the cells. Keep the click target in place until activation.
        if (gesture.pressedLink?.deferSelection) {
            gesture.dragging = true;
            return;
        }
        if (!finishEdit(false, () => select(position)) || model.sheet.name !== viewedSheet) return;
        inputState.leaveGrid = false;
        gesture.dragging = true;
        select(position, event.shiftKey || cursor.extending, false);
        grid.focus({ preventScroll: true });
    });
    grid.addEventListener('mousemove', event => {
        if (inputState.referenceDrag && inputState.referenceDrag.pointerId === undefined) {
            const position = positionFromEvent(event);
            if (!(event.buttons & 1)) inputState.referenceDrag = undefined;
            else if (position) writePickedReference(inputState.referenceDrag, position);
            return;
        }
        if (!gesture.dragging) return;
        if (!(event.buttons & 1)) {
            finishDrag();
            return;
        }
        const position = positionFromEvent(event);
        const previous = gesture.pressedLink?.position ?? cursor.end;
        if (position?.row === previous.row && position.column === previous.column) return;
        const startingLink = gesture.pressedLink;
        gesture.pressedLink = null;
        if (startingLink?.deferSelection) {
            if (!finishEdit()) {
                finishDrag();
                return;
            }
            inputState.leaveGrid = false;
            select(startingLink.position, false, false);
            grid.focus({ preventScroll: true });
        }
        if (position) select(position, true, false);
    });

    document.addEventListener('mouseup', finishDrag);
    window.addEventListener('blur', finishDrag);

    // Touch and assistive activation can send a click without a preceding mouse event.
    grid.addEventListener('click', event => {
        const notePress = pressedNote;
        pressedNote = undefined;
        if (inputState.referenceClick) {
            inputState.referenceClick = false;
            event.preventDefault();
            return;
        }
        const startingLink = gesture.pressedLink;
        gesture.pressedLink = undefined;
        const position = positionFromEvent(event);
        if (!position) return;
        if (inputState.edit?.composing || startReferencePick(event, position)) return;
        const viewedSheet = model.sheet.name;
        const directActivation = event.detail === 0 || event.pointerType === 'touch';
        if ((notePress ?? directActivation) && activatesNote(event)) {
            event.preventDefault();
            if (!worksheetActionAvailable()) return;
            const openNote = () => {
                if (model.sheet.name !== viewedSheet || !model.sheet.notes.has(address(position))) return;
                inputState.leaveGrid = false;
                select(position);
                openStructure('setNote', { first: position, last: position });
            };
            if (finishEdit(false, openNote)) openNote();
            return;
        }
        const link = model.sheet.internalLinks.get(address(position));
        const activatesLink = startingLink === undefined ? directActivation :
            startingLink?.link === link && (directActivation || event.detail === 1);
        if (event.button === 0 && link && activatesLink && (!inputState.edit || inputState.edit.sheet === viewedSheet) &&
            !event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey && !cursor.extending) {
            event.preventDefault();
            followInternalLink(link);
            return;
        }
        if (!directActivation || (!inputState.edit && position.row === cursor.end.row && position.column === cursor.end.column && !cursor.extending)) return;
        if (!finishEdit() || model.sheet.name !== viewedSheet) return;
        inputState.leaveGrid = false;
        select(position, event.shiftKey || cursor.extending, false);
        grid.focus({ preventScroll: true });
    });
    grid.addEventListener('dblclick', event => {
        // Pointer capture for a resize can retarget the double-click to the grid.
        const hit = event.target === grid ? document.elementFromPoint(event.clientX, event.clientY) : event.target;
        if (hit?.classList.contains('axis-divider') && grid.contains(hit)) {
            event.preventDefault();
            autoFitAxis(hit.dataset.axis, Number(hit.dataset.index));
            return;
        }
        if (!activatesNote(event) && !formulaOperand() && positionFromEvent(event) && finishEdit()) beginEdit(editor);
    });
    grid.addEventListener('contextmenu', event => {
        const position = positionFromEvent(event);
        if (!position) return;
        const cell = event.target.closest('.cell');
        if (!canOpenContextMenu(cell)) return;
        if (!hasVisibleSelection() || !cellInRange(cell, position.row, position.column, paintedRange)) {
            select(position, false, false);
        }
        openCellContextMenu(cell, event);
    });

    valueBar.addEventListener('focus', () => {
        if (inputState.edit?.input === valueBar || !finishEdit()) return;
        beginEdit(valueBar);
    });

    document.addEventListener('focusout', event => {
        const next = event.relatedTarget;
        if (inputState.edit && next && next !== inputState.edit.input && inWorksheetTools(event.target) &&
            !inWorksheetTools(next) && !isFormulaSheetControl(next)) finishEdit();
    });

    for (const input of [valueBar, editor]) {
        for (const event of ['focus', 'click', 'select', 'selectionchange']) {
            input.addEventListener(event, updateFormulaHelp);
        }
        input.addEventListener('compositionstart', () => {
            if (inputState.edit?.input !== input) return;
            inputState.edit.composing = true;
            updateFormulaHelp();
        });
        input.addEventListener('compositionend', () => {
            if (inputState.edit?.input !== input) return;
            inputState.edit.composing = false;
            updateFormulaHelp();
        });
        input.addEventListener('beforeinput', () => {
            if (input === valueBar && !inputState.edit && !valueBar.readOnly) beginEdit(valueBar);
            if (inputState.edit?.input === input) inputState.edit.atStart = input.selectionStart === 0;
        });
        input.addEventListener('input', event => {
            formulaHelp?.closePanel();
            if (input === valueBar && !inputState.edit && !valueBar.readOnly && beginEdit(valueBar, valueBar.value)) {
                inputState.edit.atStart = true;
            }
            if (inputState.edit?.input !== input) return;
            const inputType = event.inputType ?? '';
            const value = input.value;
            if (inputState.edit.header || !value.startsWith('=')) inputState.edit.formula = false;
            else if (inputType.startsWith('history') && value === inputState.edit.original.value) {
                inputState.edit.formula = inputState.edit.original.formula;
            } else if (!inputState.edit.value.startsWith('=') || (inputState.edit.atStart && inputType.startsWith('insert'))) {
                inputState.edit.formula = !/^(?:insertFromPaste|insertFromDrop|delete)/.test(inputType);
            }
            if (!value.startsWith("'") || inputType.startsWith('history') && value === inputState.edit.original.value) {
                inputState.edit.textPrefix = false;
            } else if (!inputState.edit.value.startsWith("'") || inputState.edit.atStart && inputType.startsWith('insert')) {
                inputState.edit.textPrefix = !/^(?:insertFromPaste|insertFromDrop|delete)/.test(inputType);
            }
            inputState.edit.value = value;
            inputState.edit.referencePick = undefined;
            inputState.referenceDrag = event.inputType === 'insertReplacementText' ? inputState.referenceDrag : undefined;
            inputState.edit.interpret = !(inputType.startsWith('history') && value === inputState.edit.original.value);
            inputState.edit.atStart = false;
            if (input === editor) valueBar.value = editor.value;
            if (inputState.edit.sheet === model.sheet.name && !validationAt(model.sheet, inputState.edit.address)) {
                element('cell-state').textContent = inputState.edit.header ? 'Table header' : inputState.edit.formula ? 'Formula' : '';
            }
            setNotice();
            updateControls();
            updateFormulaHelp();
            session.changed();
        });
        input.addEventListener('blur', event => {
            if (inputState.edit?.input === input) {
                formulaHelp?.clear();
                const next = event.relatedTarget;
                const openingPicker = !next && inputState.openingReferencePicker;
                inputState.openingReferencePicker = false;
                if (!openingPicker && !inWorksheetTools(next) && !isFormulaSheetControl(next)) finishEdit();
            }
        });
        input.addEventListener('focus', updateFormulaHelp);
        input.addEventListener('keydown', event => {
            if (showFunctionPanel(event)) return;
            if (inputState.edit?.input !== input || inputState.edit.composing || event.isComposing || event.keyCode === 229) return;
            if (event.key === 'F4' && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey &&
                canPickReference() && formulaHelp.cycleReference(input)) {
                event.preventDefault();
                return;
            }
            if (formulaHelp?.keydown(event) || !['Escape', 'Enter', 'Tab'].includes(event.key)) return;
            event.preventDefault();
            const cancel = event.key === 'Escape';
            const origin = cursor.active;
            if (!finishEdit(cancel, () => navigate(event.key, event.shiftKey))) return;
            inputState.leaveGrid = cancel;
            if (!cancel && !cursor.filterView?.hidden.has(origin.row)) navigate(event.key, event.shiftKey);
            grid.focus({ preventScroll: true });
        });
    }

    grid.addEventListener('keydown', event => {
        if (event.target !== grid || event.isComposing || !model.sheet || showFunctionPanel(event)) return;
        if (event.key === 'Escape' && worksheetDialogOpen()) return;
        if (gesture.fillDrag) {
            cancelFillDrag();
            if (event.key === 'Escape') {
                event.preventDefault();
                return;
            }
        }
        finishDrag();
        const { key, shiftKey } = event;
        if (isContextMenuKey(event)) {
            openCellContextMenu(renderedCell(cursor.active) ?? grid, event);
            return;
        }
        const shortcut = (event.ctrlKey || event.metaKey) && !event.getModifierState('AltGraph');
        if (shortcut) {
            const linkKey = window.CellBridgeCommands?.isLinkShortcut(event) ??
                (key.toLowerCase() === 'k' && !event.altKey && !shiftKey);
            if (linkKey && !hyperlinkButton.disabled) {
                event.preventDefault();
                if (!event.repeat) openStructure('setHyperlink');
            } else if (key.toLowerCase() === 't' && !event.altKey && !shiftKey && !tableCreateButton.disabled) {
                event.preventDefault();
                if (!event.repeat) openStructure('createTable');
            } else if (key.toLowerCase() === 'z' || key.toLowerCase() === 'y') {
                event.preventDefault();
                applyHistory(key.toLowerCase() === 'z' && !shiftKey);
            } else if (['b', 'i', 'u'].includes(key.toLowerCase())) {
                event.preventDefault();
                const property = { b: 'bold', i: 'italic', u: 'underline' }[key.toLowerCase()];
                toggleFormat(property, formatToggles[property]);
            } else if (key === 'Home' || key === 'End' || (event.ctrlKey && !event.altKey && Object.hasOwn(arrows, key))) {
                event.preventDefault();
                if (finishEdit()) navigate(key, shiftKey, true);
            } else if (event.ctrlKey && !event.altKey && !shiftKey && ['d', 'r'].includes(key.toLowerCase())) {
                const down = key.toLowerCase() === 'd';
                if (!(down ? fillDown : fillRight).disabled && !worksheetDialogOpen()) {
                    event.preventDefault();
                    fillSelection(down);
                }
            } else if (key.toLowerCase() === 'g') {
                event.preventDefault();
                showFormulaBar();
                nameBox.focus();
            }
            return;
        }
        if (event.altKey && !event.getModifierState('AltGraph')) {
            const arrow = key === 'ArrowDown' && renderedCell(cursor.active)?.querySelector('.filter-arrow');
            if (arrow) {
                event.preventDefault();
                if (!event.repeat) openFilter(arrow, cursor.active.column);
            } else if (key === 'ArrowDown' && !cellChoices.hidden) {
                event.preventDefault();
                reveal(cursor.active);
                positionCellChoices();
                cellChoices.focus({ preventScroll: true });
                cellChoices.showPicker?.();
            }
            return;
        }
        if (key === 'Enter' && !shiftKey && !cursor.extending && hasVisibleSelection() && cursor.active.row === cursor.end.row && cursor.active.column === cursor.end.column) {
            const link = model.sheet.internalLinks.get(address(cursor.active));
            if (link) {
                event.preventDefault();
                if (!event.repeat) followInternalLink(link);
                return;
            }
        }
        if (key === 'Tab' && (inputState.leaveGrid || (inputColumns ? nextInput.disabled :
            !hasVisibleSelection() && !nearestVisiblePosition(cursor.active)))) {
            inputState.leaveGrid = false;
            return;
        }
        inputState.leaveGrid = key === 'Escape';
        if (key === 'F2' && shiftKey) {
            event.preventDefault();
            if (!event.repeat && !noteButton.disabled) openStructure('setNote');
        } else if (key === 'Escape') {
            event.preventDefault();
            finishEdit(true);
            select(cursor.active);
        } else if (Object.hasOwn(arrows, key) || ['Enter', 'Tab', 'Home', 'End', 'PageUp', 'PageDown'].includes(key)) {
            event.preventDefault();
            if (finishEdit()) navigate(key, shiftKey);
        } else if (key === 'Delete' || key === 'Backspace') {
            event.preventDefault();
            clearSelectionContents();
        } else if (key === 'F2' || [...key].length === 1) {
            event.preventDefault();
            if (finishEdit()) beginEdit(editor, key === 'F2' ? undefined : key);
        }
    });

    document.addEventListener('keydown', event => {
        if (event.isComposing || !(event.ctrlKey || event.metaKey) || event.altKey) return;
        const key = event.key.toLowerCase();
        if (worksheetDialogOpen() && ['s', 'f', 'h'].includes(key)) {
            event.preventDefault();
            return;
        }
        if (key === 's') {
            event.preventDefault();
            session.flush({ explicit: true });
        } else if (key === 'f' && model.sheet) {
            event.preventDefault();
            openFind();
        } else if (key === 'h' && event.ctrlKey && model.sheet && !readOnlySheet(model.sheet)) {
            event.preventDefault();
            openFind(true);
        }
    });
}
