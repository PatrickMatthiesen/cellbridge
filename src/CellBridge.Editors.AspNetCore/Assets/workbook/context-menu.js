import {
    bandingLabel, canAuthorStructure, canHideRange, canOpenContextMenu, canOpenWorksheetAction, linkShortcut,
    selectedHyperlink, selectedNote, selectionTarget, tableActions, validationTarget
} from './actions.js';
import { address, columnName, rangeAddress } from './addresses.js';
import { record } from './cells.js';
import { chartTargetMatches, chartTargets } from './chart-model.js';
import { openSelectedChartCommand, selectChart } from './charts.js';
import { copySelection, pasteCopiedCells, pasteSelectionText } from './clipboard.js';
import { reportSkipped } from './draft.js';
import { inputNavigation, mac, nextInput, pasteButtons, previousInput } from './elements.js';
import {
    conditionalRangeContains, containsValidation, hasValidationReferences, overlapsTable, populatedPositions,
    rangeHasMerges, readOnlyCell, readOnlySheet, tableAt, validationAt
} from './entries.js';
import { unsupportedSelectionEdges } from './format-controls.js';
import { finishEdit, finishSelectionEdit } from './formulas.js';
import {
    axisStep, bounds, cellVisible, columnOffsets, hasVisibleSelection, nearestVisiblePosition, rowOffsets
} from './geometry.js';
import { openWorksheetContextMenu } from './grid-view.js';
import { autoFitAxis, setAxisVisibility } from './resize.js';
import { cursor, inputState, model } from './state.js';
import { openStructure, startStructure } from './structure.js';
import { structureCommandLabels } from './structure-draft.js';

export function clearSelectionContents() {
    if (readOnlySheet(model.sheet) || !finishSelectionEdit()) return;
    const result = { skipped: 0 };
    if (record(clearChanges(result))) reportSkipped(result.skipped);
}

function* clearChanges(result) {
    for (const { key, row, column } of populatedPositions(bounds())) {
        if (!cellVisible({ row, column })) continue;
        if (readOnlyCell(model.sheet, key)) {
            result.skipped++;
            continue;
        }
        yield { address: key, entry: { value: '', formula: false } };
    }
}

function structureMenuItem(kind, target, run = anchor => startStructure(kind, target, anchor)) {
    return {
        label: kind === 'toggleTableBandedRows' ? bandingLabel(!tableAt(target.first).showRowStripes) : structureCommandLabels[kind],
        shortcut: kind === 'updateChart' ? 'F2' : undefined,
        destructive: kind === 'deleteRow' || kind === 'deleteColumn' || kind === 'deleteChart',
        run
    };
}

const rowActions = ['insertRow', 'deleteRow', 'rowHeight'];
const columnActions = ['insertColumn', 'deleteColumn', 'columnWidth'];

export function openAxisContextMenu(axis, index, anchor, event) {
    if (event.type === 'click' && inputState.edit && (!canOpenWorksheetAction() || !finishEdit())) return;
    if (!canOpenContextMenu(anchor)) return;
    const position = nearestVisiblePosition({ ...cursor.active, [axis]: index });
    if (!position || position[axis] !== index) return;
    const target = { first: position, last: position };
    const commands = axis === 'row' ? rowActions : columnActions;
    const allowShift = !model.workbook.sheets.some(hasValidationReferences);
    const items = commands.filter(kind => allowShift || kind === 'rowHeight' || kind === 'columnWidth')
        .map(kind => structureMenuItem(kind, target));
    items.push(autoFitAction(axis, index));
    const offsets = axis === 'row' ? rowOffsets : columnOffsets;
    items.push(null, { label: 'Hide ' + axis, disabled: !canHideRange(offsets, index, index),
        run: () => setAxisVisibility(axis, 'hide', index, index) });
    items.push(...adjacentUnhideActions(axis, index));
    openWorksheetContextMenu(anchor, anchor.title, items, event);
}

export function autoFitAction(axis, index) {
    return { id: 'autoFit-' + axis, label: axis === 'row' ? 'AutoFit row height' : 'AutoFit column width', aliases: 'auto fit resize',
        run: () => autoFitAxis(axis, index) };
}

export function adjacentUnhideActions(axis, index) {
    const offsets = axis === 'row' ? rowOffsets : columnOffsets;
    const items = [];
    for (const step of [-1, 1]) {
        const neighbor = axisStep(offsets, index, step) ?? (step < 0 ? -1 : offsets.length - 1);
        const start = Math.min(index, neighbor) + 1, end = Math.max(index, neighbor) - 1;
        if (start > end) continue;
        const label = i => axis === 'row' ? String(i + 1) : columnName(i);
        const target = start === end ? axis + ' ' + label(start) : axis + 's ' + label(start) + '–' + label(end);
        items.push({ id: 'unhide-' + axis + '-' + step, label: 'Unhide ' + target,
            run: () => setAxisVisibility(axis, 'unhide', start, end) });
    }
    return items;
}

export function openCellContextMenu(anchor, event) {
    if (!canOpenContextMenu(anchor) || !hasVisibleSelection()) return;
    if (cursor.selectedChart) selectChart();
    const target = selectionTarget();
    const { first, last } = target;
    const range = rangeAddress(first, last);
    const label = 'Worksheet actions for ' + range;
    const copy = { label: 'Copy', shortcut: mac ? 'Meta+C' : 'Control+C', run: copySelection };
    const link = selectedHyperlink();
    const cellActions = link ? [{
        label: link.label, shortcut: linkShortcut().shortcut,
        run: anchor => openStructure('setHyperlink', target, { anchor })
    }] : [];
    const note = selectedNote();
    if (note) cellActions.push({
        label: note.label, shortcut: 'Shift+F2', run: anchor => openStructure('setNote', target, { anchor })
    });
    if (validationTarget()) cellActions.push(structureMenuItem('setValidation', target));
    if (canAuthorStructure() && !cursor.filterView && !model.peerRefreshPending &&
        model.sheet.conditionalFormats?.editable.some(rule => conditionalRangeContains(rule, cursor.active.row, cursor.active.column)))
        cellActions.push(structureMenuItem('editRule', target));
    if (!inputNavigation.hidden && !nextInput.disabled)
        cellActions.push({ label: 'Next input', run: () => nextInput.click() },
            { label: 'Previous input', run: () => previousInput.click() });
    if (!canAuthorStructure()) {
        if (cellActions.length) openWorksheetContextMenu(anchor, label, [copy, ...cellActions], event);
        return;
    }
    const multipleCells = first.row !== last.row || first.column !== last.column;
    const table = tableAt(first);
    const touchesTable = table || overlapsTable(target);
    const merged = rangeHasMerges(model.sheet, bounds());
    const formatting = [];
    if (merged) formatting.push(structureMenuItem('split', target));
    else {
        if (!touchesTable && multipleCells) formatting.push(structureMenuItem('merge', target));
        if (!unsupportedSelectionEdges.size) formatting.push(structureMenuItem('border', target));
    }
    if (table) {
        const actions = tableActions(table, target);
        if (actions.includes('resizeTable'))
            formatting.push(structureMenuItem(actions.includes('renameTableHeader') ? 'renameTableHeader' : 'resizeTable', target));
        if (!multipleCells) {
            for (const kind of ['renameTable', 'toggleTableBandedRows', 'clearTableColumnFormula'])
                if (actions.includes(kind)) formatting.push(structureMenuItem(kind, target));
        }
    } else if (!touchesTable && !merged) {
        formatting.push(structureMenuItem('createTable', target));
    }
    openWorksheetContextMenu(anchor, label, [
        copy,
        ...Object.entries(pasteButtons).map(([mode, button]) => ({
            label: button.textContent, disabled: button.disabled, title: button.title, run: () => pasteCopiedCells(mode)
        })),
        { label: 'Paste text', title: 'Paste plain text from the clipboard', run: pasteSelectionText },
        clearContentsAction(target),
        ...cellActions,
        ...(formatting.length && !containsValidation(bounds()) ? [null, ...formatting] : [])
    ], event);
}

export function clearContentsAction({ first, last }) {
    const requiresValue = first.row === last.row && first.column === last.column &&
        validationAt(model.sheet, address(first))?.allowBlank === false;
    return { id: 'clearContents', label: 'Clear contents', shortcut: 'Delete',
        title: requiresValue ? 'This input requires a value.' : undefined,
        disabled: requiresValue || clearChanges({ skipped: 0 }).next().done, run: clearSelectionContents };
}

export function openChartContextMenu(node, anchor, event) {
    const target = chartTargets.get(node);
    if (!target || !node.isConnected || !canOpenContextMenu()) return;
    selectChart(target.key);
    if (!chartTargetMatches(target)) return;
    const actions = target.chart.id ? ['updateChart', 'positionChart', 'deleteChart'] : ['positionChart', 'deleteChart'];
    openWorksheetContextMenu(anchor, 'Chart actions for ' + target.title, actions
        .map(kind => structureMenuItem(kind, undefined, anchor => openSelectedChartCommand(kind, target, anchor))), event);
}
