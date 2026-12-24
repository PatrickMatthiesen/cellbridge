import { canOpenInteractiveWorksheetAction, canOpenWorksheetAction } from './actions.js';
import { columnCount, rowCount } from './addresses.js';
import { chartPositionPreview, grid } from './elements.js';
import { columnsAt100, leftOf, positionVisible, rowsAt100, topOf, zoom } from './geometry.js';
import { cursor, gesture, model } from './state.js';

export const chartTargets = new WeakMap();

const sameChartAnchors = (chart, other) => ['start', 'end'].every(edge => chart[edge] && other[edge] &&
    ['row', 'column', 'x', 'y'].every(field => chart[edge][field] === other[edge][field]));

export function savedChartTarget(chart, charts, saved) {
    if (!saved) return;
    let matchesChart;
    if (chart.id != null) {
        if (typeof chart.id !== 'string' || !chart.id) return;
        matchesChart = candidate => candidate.id === chart.id;
    } else {
        // Only older projections rely on unique titles. Never fall back from a missing ID in a mixed drawing.
        const title = chart.title?.trim();
        if (!title || title.length > 120 || saved.some(candidate => candidate.id != null)) return;
        matchesChart = candidate => candidate.title?.trim().toUpperCase() === title.toUpperCase();
    }
    const matches = saved.filter(matchesChart);
    if (matches.length === 1 && (charts === saved || charts.filter(matchesChart).length === 1) &&
        sameChartAnchors(matches[0], chart)) return matches[0];
}

export function chartIdentity(target) {
    return target.chart.id ? { chart: { id: target.chart.id } } : { name: target.title };
}

export function paintChartSelection(node, selected) {
    node.classList.toggle('chart-selected', selected);
    const select = node.querySelector('.chart-select');
    if (select.getAttribute('aria-pressed') !== String(selected)) select.setAttribute('aria-pressed', selected);
    const remove = node.querySelector('.chart-delete');
    const target = chartTargets.get(node);
    const cannotDelete = !target || !chartTargetMatches(target) || !canOpenWorksheetAction();
    if (remove.hidden === selected) remove.hidden = !selected;
    if (remove.disabled !== cannotDelete) remove.disabled = cannotDelete;
    const cannotEdit = !canOpenInteractiveWorksheetAction();
    for (const handle of node.querySelectorAll('.chart-edit, .chart-move, .chart-resize')) {
        if (handle.hidden === selected) handle.hidden = !selected;
        if (handle.disabled !== cannotEdit) handle.disabled = cannotEdit;
    }
}

export function chartTargetMatches(target) {
    if (cursor.selectedChart !== target.key || model.sheet?.name !== target.sheet || model.peerRefreshPending) return false;
    return Boolean(savedChartTarget(target.chart, model.sheet.charts, model.sheet.charts));
}

export function occupiedChartRange({ start, end }) {
    return {
        first: { row: start.row, column: start.column },
        last: { row: Math.min(rowCount - 1, end.row - Number(end.y === 0)),
            column: Math.min(columnCount - 1, end.column - Number(end.x === 0)) }
    };
}

export function chartPositionBox({ first, last }) {
    if (first.row < 0 || first.column < 0 || last.row >= rowCount || last.column >= columnCount ||
        last.row - first.row < 2 || last.column - first.column < 1 || !positionVisible(first)) return;
    const left = leftOf(first.column);
    const top = topOf(first.row);
    const width = leftOf(last.column + 1) - left;
    const height = topOf(last.row + 1) - top;
    const scale = zoom / 100;
    if (columnsAt100[last.column + 1] - columnsAt100[first.column] < 132 ||
        rowsAt100[last.row + 1] - rowsAt100[first.row] < 100 || width / scale < 132 || height / scale < 100) return;
    return { left, top, width, height };
}

export function cancelChartDrag() {
    if (!gesture.chartDrag) return;
    const { pointerId } = gesture.chartDrag;
    gesture.chartDrag = undefined;
    chartPositionPreview.hidden = true;
    if (grid.hasPointerCapture(pointerId)) grid.releasePointerCapture(pointerId);
}
