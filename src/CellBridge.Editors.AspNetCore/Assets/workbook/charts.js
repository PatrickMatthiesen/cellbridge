import { canOpenInteractiveWorksheetAction, canOpenWorksheetAction, isContextMenuKey } from './actions.js';
import { clamp, columnCount, rangeAddress, rangeLabel, rowCount } from './addresses.js';
import {
    cancelChartDrag, chartIdentity, chartPositionBox, chartTargetMatches, chartTargets, occupiedChartRange,
    paintChartSelection, savedChartTarget
} from './chart-model.js';
import { updateClipboardControls, updateWorksheetActions } from './controls.js';
import { chartLayer, chartPositionPreview, grid } from './elements.js';
import { readOnlySheet } from './entries.js';
import { bounds, columnOffsets, columnsAt100, indexAt, leftOf, rowOffsets, rowsAt100, topOf, zoom } from './geometry.js';
import { closeWorksheetContextMenu, worksheetContextAnchor } from './grid-view.js';
import { refreshPanelTarget } from './panels.js';
import { cursor, edits, gesture, model, transfer } from './state.js';

let commands;

const chartSignatures = new WeakMap();
let renderedCharts;

export function renderCharts() {
    const preview = edits.calculation?.sheets?.get(model.sheet?.name);
    const saved = model.sheet?.charts;
    const charts = preview ? preview.charts : saved;
    const stale = Boolean(edits.calculation && !preview);
    const editable = Boolean(model.workbook?.canWrite && !readOnlySheet(model.sheet));
    const sheetName = model.sheet?.name;
    const sameLayer = renderedCharts && renderedCharts.sheetName === sheetName && renderedCharts.rowOffsets === rowOffsets &&
        renderedCharts.columnOffsets === columnOffsets && renderedCharts.editable === editable;
    if (sameLayer && renderedCharts.charts === charts && renderedCharts.saved === saved && renderedCharts.stale === stale) return;
    const previous = renderedCharts?.entries ?? [];
    const entries = (charts ?? []).map((chart, index) => {
        const target = editable && savedChartTarget(chart, charts, saved);
        // Chart objects are immutable within a response. Compare content only across snapshots.
        if (!chartSignatures.has(chart)) chartSignatures.set(chart, JSON.stringify(chart));
        const key = chartSignatures.get(chart);
        const targetKey = target && (target.id ?? target.title);
        const existing = previous[index];
        if (sameLayer && existing?.key === key && existing.targetKey === targetKey) {
            if (renderedCharts.stale !== stale && existing.node)
                window.CellBridgeWorkbookCharts.updateStatus(existing.node.querySelector('.chart-graphic'), chart, stale);
            return existing;
        }
        const actions = editable ? node => addChartActions(node, chart, index, target) : undefined;
        const node = window.CellBridgeWorkbookCharts.render([chart], columnOffsets, rowOffsets, zoom,
            { stale, actions, columnsAt100, rowsAt100: cursor.filterView ? undefined : rowsAt100 }).firstElementChild;
        return { key, targetKey, node };
    });
    renderedCharts = { sheetName, rowOffsets, columnOffsets, editable, entries, charts, saved, stale };
    if (previous.length === entries.length && previous.every((entry, index) => entry === entries[index])) return;

    cancelChartDrag();
    const focused = document.activeElement;
    const focusedChart = chartLayer.contains(focused) ? focused.closest('.workbook-chart')?.dataset.chartKey : undefined;
    for (const [index, entry] of previous.entries()) {
        if (entry === entries[index] || !entry.node) continue;
        if (worksheetContextAnchor && entry.node.contains(worksheetContextAnchor)) closeWorksheetContextMenu();
        entry.node.remove();
    }
    let next = null;
    for (let index = entries.length - 1; index >= 0; index--) {
        const node = entries[index].node;
        if (!node) continue;
        if (node.parentNode !== chartLayer) chartLayer.insertBefore(node, next);
        next = node;
    }
    if (cursor.selectedChart && !chartLayer.querySelector('.chart-selected')) cursor.selectedChart = undefined;
    updateWorksheetActions();
    if (focusedChart && !focused.isConnected) {
        const chart = [...chartLayer.children].find(node => node.dataset.chartKey === focusedChart);
        const control = chart?.getElementsByClassName(focused.className)[0];
        (control && !control.disabled && !control.hidden ? control : chart?.querySelector('.chart-select') ?? grid)
            .focus({ preventScroll: true });
    }
}

function addChartActions(node, chart, index, saved) {
    const title = chart.title?.trim() || String(index + 1);
    const key = JSON.stringify([model.sheet.name, index, chart.id, chart.id ? null : title, chart.start, chart.end]);
    node.dataset.chartKey = key;
    node.style.pointerEvents = 'auto';
    const select = document.createElement('button');
    select.type = 'button';
    select.className = 'chart-select';
    select.textContent = '⋯';
    select.title = 'Select chart ' + title;
    select.setAttribute('aria-label', select.title);
    const remove = document.createElement('button');
    remove.type = 'button';
    remove.className = 'chart-delete';
    remove.textContent = '×';
    remove.title = 'Delete chart';
    remove.setAttribute('aria-label', remove.title);
    if (!saved) {
        remove.title = 'This chart cannot be deleted here.';
        remove.setAttribute('aria-description', remove.title);
    }
    remove.addEventListener('click', () => {
        if (node.isConnected && cursor.selectedChart === key) openSelectedChartCommand('deleteChart');
    });
    select.addEventListener('click', event => {
        if (event.detail <= 1) selectChart(cursor.selectedChart === key ? undefined : key);
    });
    node.addEventListener('mousedown', event => {
        // Keep the draft focused until the plot click can commit it and select the chart.
        if (event.button === 0 && !event.target.closest('button')) event.preventDefault();
    });
    node.addEventListener('click', event => {
        if (event.target.closest('button') || !commands.finishEdit()) return;
        // Committing a draft can redraw the chart layer.
        const control = node.isConnected ? select : [...chartLayer.children]
            .find(chart => chart.dataset.chartKey === key)?.querySelector('.chart-select');
        if (!control) return;
        if (cursor.selectedChart !== key) selectChart(key);
        control.focus({ preventScroll: true });
    });
    node.addEventListener('keydown', event => {
        if (isContextMenuKey(event)) {
            commands.openChartContextMenu(node, event.target.closest('button') ?? select, event);
            return;
        }
        if (saved?.id && event.key === 'F2' && !event.altKey && !event.ctrlKey && !event.metaKey &&
            !event.shiftKey && canOpenInteractiveWorksheetAction()) {
            event.preventDefault();
            selectChart(key);
            openSelectedChartCommand('updateChart');
            return;
        }
        if (cursor.selectedChart !== key) return;
        if (event.key === 'Delete' && !remove.disabled) {
            event.preventDefault();
            remove.click();
        } else if (event.key === 'Escape') {
            event.preventDefault();
            selectChart();
            select.focus({ preventScroll: true });
        }
    });
    node.append(select, remove);
    if (saved) {
        const target = { key, sheet: model.sheet.name, chart: saved, title: saved.title?.trim() || 'Chart ' + title };
        chartTargets.set(node, target);
        node.addEventListener('contextmenu', event => {
            commands.openChartContextMenu(node, event.target.closest('button') ?? select, event);
        });
        select.setAttribute('aria-keyshortcuts', saved.id ? 'F2 Shift+F10 ContextMenu' : 'Shift+F10 ContextMenu');
        if (saved.id) {
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'chart-edit';
            button.textContent = '✎';
            button.title = 'Edit chart (F2)';
            button.setAttribute('aria-label', 'Edit chart');
            button.setAttribute('aria-controls', 'worksheet-inspector');
            button.addEventListener('click', () => {
                if (node.isConnected) openSelectedChartCommand('updateChart', target);
            });
            node.append(button);
        }
        const range = occupiedChartRange(chart);
        for (const [action, label, symbol] of [['move', 'Move', '✥'], ['resize', 'Resize', '↘']]) {
            const handle = document.createElement('button');
            handle.type = 'button';
            handle.className = 'chart-' + action;
            handle.textContent = symbol;
            handle.title = label + ' chart ' + title;
            handle.setAttribute('aria-label', handle.title);
            handle.setAttribute('aria-haspopup', 'dialog');
            handle.addEventListener('pointerdown', event => startChartDrag(event, target, range, action));
            handle.addEventListener('click', event => {
                if (event.detail === 0 && canOpenInteractiveWorksheetAction() && chartTargetMatches(target)) {
                    commands.openStructure('positionChart', range, { chartTarget: target, anchor: handle });
                }
            });
            node.append(handle);
        }
    }
    paintChartSelection(node, key === cursor.selectedChart);
}

export function selectChart(key) {
    if (key !== cursor.selectedChart) {
        transfer.pasteTextTarget = undefined;
        closeWorksheetContextMenu();
    }
    cancelChartDrag();
    cursor.selectedChart = key;
    refreshPanelTarget();
    updateClipboardControls();
    for (const node of chartLayer.children) {
        if (node.dataset.chartKey) paintChartSelection(node, node.dataset.chartKey === key);
    }
    updateWorksheetActions();
}

export function openSelectedChartCommand(kind, target = chartTargets.get(chartLayer.querySelector('.chart-selected')), anchor) {
    if (!target || !chartTargetMatches(target)) return;
    if (kind === 'deleteChart') {
        if (!canOpenWorksheetAction() || !commands.finishEdit() || !chartTargetMatches(target)) return;
        void commands.runStructure({ kind, sheet: target.sheet, range: rangeLabel(bounds()), ...chartIdentity(target) },
            { chartTarget: target });
    } else if (canOpenInteractiveWorksheetAction()) {
        commands.openStructure(kind, occupiedChartRange(target.chart), { chartTarget: target, anchor });
    }
}

function startChartDrag(event, target, range, action) {
    if (event.button !== 0 || !event.isPrimary || gesture.chartDrag ||
        !canOpenInteractiveWorksheetAction() || !chartTargetMatches(target)) return;
    event.preventDefault();
    event.currentTarget.focus({ preventScroll: true });
    try {
        grid.setPointerCapture(event.pointerId);
    } catch {
        return;
    }
    const { first, last } = range;
    gesture.chartDrag = {
        pointerId: event.pointerId, target, range, action,
        x: event.clientX, y: event.clientY,
        originX: event.clientX + grid.scrollLeft, originY: event.clientY + grid.scrollTop,
        left: action === 'move' ? leftOf(first.column) : leftOf(last.column + 1),
        top: action === 'move' ? topOf(first.row) : topOf(last.row + 1)
    };
}

function nearestChartLine(offsets, coordinate) {
    const i = indexAt(offsets, coordinate);
    return coordinate - offsets[i] > offsets[i + 1] - coordinate ? i + 1 : i;
}

function chartDragProposal() {
    const { x, y, originX, originY, left, top, range, action } = gesture.chartDrag;
    const dx = x + grid.scrollLeft - originX;
    const dy = y + grid.scrollTop - originY;
    if (Math.max(Math.abs(dx), Math.abs(dy)) < 3) return;
    const column = nearestChartLine(columnOffsets, left + dx);
    const row = nearestChartLine(rowOffsets, top + dy);
    let { first, last } = range;
    if (action === 'move') {
        const rows = last.row - first.row;
        const columns = last.column - first.column;
        first = { row: clamp(row, rowCount - rows), column: clamp(column, columnCount - columns) };
        last = { row: first.row + rows, column: first.column + columns };
    } else {
        last = { row: row - 1, column: column - 1 };
    }
    const box = chartPositionBox({ first, last });
    if (!box || rangeAddress(first, last) === rangeAddress(range.first, range.last)) return;
    return { first, last, box };
}

function paintChartDrag() {
    const proposal = chartDragProposal();
    chartPositionPreview.hidden = !proposal;
    if (!proposal) return;
    for (const [dimension, value] of Object.entries(proposal.box)) chartPositionPreview.style[dimension] = value + 'px';
    chartPositionPreview.textContent = rangeAddress(proposal.first, proposal.last);
}

function trackChartPointer(event) {
    if (event.pointerId !== gesture.chartDrag?.pointerId) return false;
    if (!canOpenInteractiveWorksheetAction() || !chartTargetMatches(gesture.chartDrag.target)) {
        cancelChartDrag();
        return false;
    }
    gesture.chartDrag.x = event.clientX;
    gesture.chartDrag.y = event.clientY;
    return true;
}

export function bindCharts(handlers) {
    commands = handlers;
    grid.addEventListener('pointermove', event => {
        if (!trackChartPointer(event)) return;
        if (event.buttons & 1) paintChartDrag();
        else cancelChartDrag();
    });
    grid.addEventListener('pointerup', event => {
        if (event.button !== 0 || !trackChartPointer(event)) return;
        const { target } = gesture.chartDrag;
        const proposal = chartDragProposal();
        cancelChartDrag();
        if (proposal && chartTargetMatches(target)) {
            void commands.runStructure({
                kind: 'positionChart', sheet: model.sheet.name,
                range: rangeAddress(proposal.first, proposal.last), ...chartIdentity(target)
            }, { chartTarget: target });
        }
    });
    for (const type of ['pointercancel', 'lostpointercapture']) {
        grid.addEventListener(type, event => {
            if (event.target === grid && event.pointerId === gesture.chartDrag?.pointerId) cancelChartDrag();
        });
    }
    grid.addEventListener('scroll', () => {
        if (gesture.chartDrag) paintChartDrag();
    }, { passive: true });
    document.addEventListener('focusout', cancelChartDrag);
    window.addEventListener('blur', cancelChartDrag);
    document.addEventListener('keydown', event => {
        if (!gesture.chartDrag || event.key !== 'Escape') return;
        event.preventDefault();
        event.stopPropagation();
        cancelChartDrag();
    }, { capture: true });
}
