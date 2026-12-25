import {
    bandingLabel, canAuthorStructure, canEditHeader, canEditSelection, canHideRange, canManageSheet,
    canNameSelection, canOpenContextMenu, canOpenInteractiveWorksheetAction, canResizeAxis, canSortSelection,
    canUseHistory, directTableSort, hasFilterArrow, historyBlocked, linkShortcut, selectedHyperlink,
    selectedNote, selectionTarget, submittedUndoCell, tableActions, validationTarget, worksheetDialogOpen
} from './actions.js';
import { address, positionIndex, rangeAddress, rangeLabel } from './addresses.js';
import { cancelChartDrag, chartTargetMatches, chartTargets, paintChartSelection } from './chart-model.js';
import { updateCalculationStatus, updateSummary } from './display.js';
import { dirty, editChanged, editWorksheet, updateSaveStatus } from './draft.js';
import {
    addSheetButton, autoSumButton, chartLayer, chartTools, chartToolsButton, copyCellsButton, editor, element,
    extendButton, extendViewButton, fillDown, fillHandle, fillRight, filterButton, filterClear, findBar,
    findButton, findNext, findPrevious, findText, followSheetLink, freezeFirstColumn, freezeFirstRow,
    freezePanes, grid, hyperlinkButton, nameBox, namesButton, noteButton, pasteButtons, pasteTextButton,
    pasteToolsButton, redoButton, removeAutoFilter, replaceAll, replaceButton, replaceRow, saveButton,
    setAutoFilter, sheetMenuButton, sheetNameApply, sheetNameCancel, sheetNameForm, sheetNameInput,
    sortAscending, sortDescending, structureDialog, structureShortcuts, tableTools, tableToolsButton,
    toggleGridlines, toggleReplace, undoButton, unfreezePanes, valueBar, viewNamesButton, viewToolsButton
} from './elements.js';
import {
    containsValidation, entryAt, hasValidationReferences, mergeAt, originalEntry, overlapsTable,
    rangeHasMerges, readOnlyCell, readOnlySheet, tableAt, validationAcceptsEntry, validationAt,
    validationInputMode, validationInstruction
} from './entries.js';
import { matches } from './find-index.js';
import { unsupportedSelectionEdges, updateFormatControls } from './format-controls.js';
import {
    bounds, columnOffsets, hasHiddenColumns, hasHiddenRows, hasVisibleSelection, rowOffsets
} from './geometry.js';
import {
    cancelAxisResize, closeWorksheetContextMenu, updateContextHeaderStops, worksheetContextAnchor
} from './grid-view.js';
import { updateCellChoices } from './inputs.js';
import { refreshPanelTarget } from './panels.js';
import { session } from './session.js';
import { authoring, cursor, gesture, inputState, model, redo, submission, transfer, undo } from './state.js';

const structureButton = element('structure');

const hyperlinkLabel = hyperlinkButton.querySelector('span');
const followWebLink = element('follow-web-link');

const findResult = element('find-result');

export function updateSelectionDetails() {
    updateFormatControls();
    updateSummary(bounds());
}

export function updateValueBar() {
    if (!gesture.dragging) updateSelectionDetails();
    updateCalculationStatus();
    if (!model.sheet) return;
    const range = bounds();
    const { top, bottom, left, right } = range;
    const first = address({ row: top, column: left });
    const last = address({ row: bottom, column: right });
    const browsing = inputState.edit && inputState.edit.sheet !== model.sheet.name;
    const cellAddress = browsing ? inputState.edit.address : address(cursor.active);
    const visible = hasVisibleSelection();
    const worksheet = browsing ? editWorksheet() : model.sheet;
    const entry = browsing ? inputState.edit.original : visible ? entryAt(worksheet, cellAddress) : { value: '', formula: false };
    const readOnly = (!browsing && !visible) || !worksheet || readOnlyCell(worksheet, cellAddress);
    const header = !browsing && visible && canEditHeader(cellAddress);
    fillHandle.hidden = readOnly || Boolean(inputState.edit || mergeAt(cursor.active) || mergeAt(cursor.end));
    fillHandle.classList.toggle('beside-filter', Boolean(hasFilterArrow(bottom, right)));
    const validation = readOnly ? undefined : validationAt(worksheet, cellAddress);
    if (document.activeElement !== nameBox) nameBox.value = first === last ? first : first + ':' + last;
    if (inputState.edit?.input !== valueBar) valueBar.value = inputState.edit?.input.value ?? entry.value;
    valueBar.setAttribute('aria-label', header ? 'Table header for ' + cellAddress
        : browsing ? 'Formula for ' + inputState.edit.sheet + '!' + cellAddress
        : visible ? 'Formula or value for ' + cellAddress : 'Formula or value');
    valueBar.readOnly = authoring.applying || inputState.edit?.input === editor || readOnly && !header;
    valueBar.inputMode = validationInputMode(validation);
    const cellState = element('cell-state');
    cellState.textContent = browsing ? 'Editing ' + inputState.edit.sheet + '!' + cellAddress
        : !visible ? 'No visible cell selected.'
        : header ? 'Table header'
        : worksheet.internalLinks.has(cellAddress) ? 'Worksheet link · Enter to follow · ' + linkShortcut().label
        : worksheet.links.has(cellAddress) ? 'Web link · ' + linkShortcut().label : readOnly ? 'Read-only cell'
        : validation ? validation.prompt ?? validationInstruction(validation)
        : (inputState.edit?.formula ?? entry.formula) ? 'Formula' : '';
    if (validation && !validationAcceptsEntry(validation, originalEntry(model.sheet, cellAddress))) {
        cellState.textContent += ' Undo can restore the original value only before saving.';
    }
    for (const input of [valueBar, editor]) {
        input.setAttribute('aria-describedby', validation ? 'cell-state formula-result-status' : 'formula-result-status');
    }
    updateCellChoices(browsing ? undefined : validation, cellAddress, entry);
    extendButton.disabled = !visible;
    updateDataControls();
    updateWorksheetActions();
    updateFindControls();
}

export function updateControls() {
    refreshPanelTarget();
    const changed = dirty();
    const canEdit = Boolean(model.workbook?.canEdit);
    saveButton.disabled = authoring.applying || !changed || !canEdit || submission.conflictRequiresReload ||
        Boolean(session.recoveryMessage || session.saveBlock);
    updateWorksheetActions();
    updateSheetActions();
    grid.toggleAttribute('data-editing-cell', Boolean(inputState.edit));
    const resizable = canResizeAxis();
    grid.toggleAttribute('data-can-resize', resizable);
    if (!resizable) cancelAxisResize();
    if (!canOpenInteractiveWorksheetAction()) cancelChartDrag();
    if (worksheetContextAnchor && !canOpenContextMenu(worksheetContextAnchor)) closeWorksheetContextMenu();
    updateContextHeaderStops();
    if (canOpenContextMenu(grid)) grid.setAttribute('aria-keyshortcuts', 'Shift+F10 ContextMenu');
    else grid.removeAttribute('aria-keyshortcuts');
    updateDataControls();
    undoButton.disabled = !canUseHistory(undo.at(-1)) ||
        (!editChanged() && (historyBlocked(undo.at(-1)) || Boolean(submittedUndoCell(undo.at(-1)))));
    redoButton.disabled = !canUseHistory(redo.at(-1)) || historyBlocked(redo.at(-1));
    findButton.disabled = !model.sheet;
    updateSaveStatus(changed);
}

export function updateSheetActions() {
    addSheetButton.disabled = !sheetNameForm.hidden || !canManageSheet(model.sheet?.name);
    sheetMenuButton.disabled = addSheetButton.disabled || !window.CellBridgeMenu;
    if (sheetMenuButton.disabled && sheetMenuButton.getAttribute('aria-expanded') === 'true') {
        window.CellBridgeMenu?.close();
    }
    sheetNameInput.readOnly = authoring.applying;
    sheetNameApply.disabled = !canManageSheet(authoring.sheetNameTarget?.name);
    sheetNameCancel.disabled = authoring.applying;
}

export function updateDataControls() {
    updateClipboardControls();
    filterButton.disabled = !model.sheet || authoring.applying || !cursor.filterView && !hasVisibleSelection();
    filterButton.setAttribute('aria-pressed', String(Boolean(cursor.filterView)));
    filterClear.hidden = !cursor.filterView;
    filterClear.disabled = authoring.applying;
    const range = bounds();
    const { top, bottom, left, right } = range;
    const unavailable = !canEditSelection() || authoring.applying;
    autoSumButton.disabled = unavailable || top === bottom && left === right && containsValidation(range);
    fillDown.disabled = unavailable || top === bottom;
    fillRight.disabled = unavailable || left === right;
    const disabled = unavailable || !canSortSelection(range);
    const direct = !disabled && directTableSort(range);
    const sortButton = element('sort-button');
    if (sortButton) sortButton.disabled = disabled;
    for (const button of [sortAscending, sortDescending]) {
        button.disabled = disabled;
        if (direct) button.removeAttribute('aria-haspopup');
        else button.setAttribute('aria-haspopup', 'dialog');
    }
}

export function showReplace(show) {
    replaceRow.hidden = !show;
    toggleReplace.setAttribute('aria-expanded', show);
    toggleReplace.title = show ? 'Hide replace options' : 'Show replace options (Ctrl + H)';
    toggleReplace.setAttribute('aria-label', toggleReplace.title);
}

export function updateFindControls() {
    if (findBar.hidden) return;
    const ordinal = matches.get(positionIndex(cursor.active));
    findPrevious.disabled = findNext.disabled = !matches.size;
    findResult.textContent = !findText.value ? '' : !matches.size ? 'No matches'
        : ordinal ? ordinal + ' of ' + matches.size : matches.size + ' found';
    toggleReplace.disabled = readOnlySheet(model.sheet);
    if (toggleReplace.disabled) showReplace(false);
    replaceAll.disabled = !matches.size || toggleReplace.disabled || !hasVisibleSelection();
    const key = address(cursor.active);
    replaceButton.disabled = replaceAll.disabled || !ordinal || readOnlyCell(model.sheet, key) || entryAt(model.sheet, key).formula;
}

export function canPasteSelection() {
    return (!inputState.edit || inputState.edit.sheet === model.sheet?.name) && hasVisibleSelection() && !readOnlySheet(model.sheet) && !model.peerRefreshPending &&
        !submission.conflictRequiresReload && !session.recoveryMessage && !authoring.applying && !worksheetDialogOpen() &&
        !gesture.dragging && !gesture.fillDrag && !gesture.axisResize && !cursor.selectedChart;
}

export function updateClipboardControls() {
    copyCellsButton.disabled = !hasVisibleSelection() || authoring.applying || Boolean(cursor.selectedChart) ||
        Boolean(inputState.edit && inputState.edit.sheet !== model.sheet.name);
    pasteToolsButton.disabled = pasteTextButton.disabled = !canPasteSelection();
    for (const [mode, button] of Object.entries(pasteButtons)) {
        button.disabled = pasteToolsButton.disabled || !transfer.copiedRange ||
            mode === 'formatting' && containsValidation(bounds());
        button.title = transfer.copiedRange ? button.textContent + ' from ' + transfer.copiedRange.source : 'Copy cells in this workbook first';
    }
    const source = transfer.copiedRange?.source ?? 'Copy cells in this workbook first';
    if (element('paste-source').textContent !== source) element('paste-source').textContent = source;
}

export function updateDirectLink(link) {
    // Only expose the saved, validated projection for the current single-cell selection.
    if (link?.url && followWebLink.getAttribute('href') !== link.url) {
        followWebLink.href = followWebLink.title = link.url;
        followWebLink.hidden = false;
    } else if (!link?.url && !followWebLink.hidden) {
        followWebLink.hidden = true;
        followWebLink.removeAttribute('href');
        followWebLink.removeAttribute('title');
    }
    const target = link?.internal;
    const destination = target && target.targetSheet + '!' + address(target.target);
    if (destination && followSheetLink.title !== destination) {
        followSheetLink.title = destination;
        followSheetLink.setAttribute('aria-label', 'Go to ' + destination);
        followSheetLink.hidden = false;
    } else if (!destination && !followSheetLink.hidden) {
        followSheetLink.hidden = true;
        followSheetLink.removeAttribute('title');
        followSheetLink.removeAttribute('aria-label');
    }
}

export function updateWorksheetActions() {
    const visible = hasVisibleSelection();
    const note = selectedNote();
    const noteLabel = note?.label ?? 'Add note';
    noteButton.disabled = !note || authoring.applying || Boolean(submission.changes);
    if (noteButton.getAttribute('aria-label') !== noteLabel) {
        noteButton.setAttribute('aria-label', noteLabel);
        noteButton.title = noteLabel + ' (Shift+F2)';
    }
    const link = selectedHyperlink();
    const label = link?.label ?? 'Add link';
    hyperlinkButton.disabled = !link || authoring.applying || Boolean(submission.changes);
    const toolbarLink = element('toolbar-link-button');
    if (toolbarLink) {
        toolbarLink.disabled = hyperlinkButton.disabled;
        toolbarLink.title = label + ' (' + linkShortcut().label + ')';
    }
    const linked = Boolean(link?.url || link?.internal);
    hyperlinkButton.classList.toggle('has-link', linked);
    updateDirectLink(structureDialog.open || hyperlinkButton.disabled ? undefined : link);
    if (hyperlinkButton.getAttribute('aria-label') !== label) {
        hyperlinkLabel.hidden = !linked;
        hyperlinkLabel.textContent = linked ? link.editable ? 'Edit' : 'View' : '';
        hyperlinkButton.setAttribute('aria-label', label);
        hyperlinkButton.title = label + ' (' + linkShortcut().label + ')';
    }
    const blocked = !canAuthorStructure() || authoring.applying || Boolean(submission.changes);
    const chart = chartLayer.querySelector('.chart-selected');
    const chartTarget = chartTargets.get(chart);
    const target = selectionTarget();
    const { first, last } = target;
    const allowStructure = visible && !containsValidation(bounds());
    const allowShift = !model.workbook?.sheets.some(hasValidationReferences);
    const table = !blocked && visible && !chart && tableAt(first);
    const tableCommands = table ? tableActions(table, target) : [];
    const chartAvailable = !blocked && chartTarget && chartTargetMatches(chartTarget);
    const merged = visible && rangeHasMerges(model.sheet, bounds());
    const touchesTable = visible && overlapsTable(target);
    const dataRows = last.row - first.row;
    const valueColumns = last.column - first.column;
    const available = {
        setDropdown: !blocked && Boolean(validationTarget(true)),
        setValidation: !blocked && Boolean(validationTarget()),
        editRule: Boolean(model.sheet?.conditionalFormats?.editable.length) && !chart && !cursor.filterView && !model.peerRefreshPending,
        rowHeight: true,
        columnWidth: true,
        hideRows: visible && canHideRange(rowOffsets, first.row, last.row),
        hideColumns: visible && canHideRange(columnOffsets, first.column, last.column),
        showRows: hasHiddenRows,
        showColumns: hasHiddenColumns,
        insertRow: allowShift, deleteRow: allowShift,
        insertColumn: allowShift, deleteColumn: allowShift,
        merge: allowStructure && (dataRows > 0 || valueColumns > 0) && !merged && !touchesTable,
        split: allowStructure && merged,
        border: allowStructure && !merged && !unsupportedSelectionEdges.size,
        createTable: !chart && allowStructure && !merged && !touchesTable,
        addChart: !chart && dataRows >= 1 && dataRows <= 128 && valueColumns >= 1 && valueColumns <= 6
    };
    structureButton.disabled = blocked;
    const layout = model.sheet?.layout;
    namesButton.disabled = viewNamesButton.disabled = authoring.applying || Boolean(submission.changes) ||
        !model.sheet || (!canNameSelection() && !model.workbook.namedRanges.size);
    const print = element('print');
    print.disabled = !model.sheet || authoring.applying || Boolean(inputState.edit && inputState.edit.sheet !== model.sheet.name);
    viewToolsButton.disabled = blocked && viewNamesButton.disabled;
    freezeFirstRow.disabled = freezeFirstColumn.disabled = toggleGridlines.disabled = blocked;
    extendViewButton.disabled = blocked || !visible;
    freezePanes.disabled = blocked || !visible || (cursor.active.row === 0 && cursor.active.column === 0);
    unfreezePanes.disabled = blocked || !(layout?.frozenRows || layout?.frozenColumns);
    const gridlineLabel = layout?.showGridLines === false ? 'Show gridlines' : 'Hide gridlines';
    if (toggleGridlines.textContent !== gridlineLabel) toggleGridlines.textContent = gridlineLabel;
    const savedFilter = model.sheet?.autoFilter && rangeLabel(model.sheet.autoFilter);
    const clearFilters = element('clear-auto-filter-criteria');
    clearFilters.hidden = !(savedFilter && layout?.autoFilterCriteria?.length);
    clearFilters.disabled = clearFilters.hidden || blocked || Boolean(cursor.filterView)
        || model.peerRefreshPending || layout?.canEditAutoFilterCriteria !== true;
    const filterBlocked = blocked || layout?.canEditAutoFilter !== true || Boolean(cursor.filterView) || model.peerRefreshPending;
    const filterRange = rangeAddress(first, last);
    setAutoFilter.disabled = filterBlocked || !visible || !!chart || !dataRows || merged || touchesTable ||
        savedFilter === filterRange;
    removeAutoFilter.hidden = !savedFilter;
    removeAutoFilter.disabled = filterBlocked || !savedFilter;
    const setLabel = (savedFilter ? 'Replace filter range' : 'Add filter arrows') +
        (setAutoFilter.disabled ? '' : ' · ' + filterRange);
    const removeLabel = 'Remove filter arrows' + (savedFilter ? ' · ' + savedFilter : '');
    if (setAutoFilter.textContent !== setLabel) setAutoFilter.textContent = setLabel;
    if (removeAutoFilter.textContent !== removeLabel) removeAutoFilter.textContent = removeLabel;
    tableToolsButton.disabled = blocked || !visible || !!chart;
    chartToolsButton.disabled = chart ? !chartAvailable : blocked || !visible;
    const chartQuick = element('chart-quick-button');
    if (chartQuick) {
        chartQuick.disabled = chart ? !(chartAvailable && chartTarget.chart.id) : !available.addChart || blocked;
        chartQuick.toggleAttribute('data-selected', !!chart);
        chartQuick.title = chart ? 'Edit chart' : 'Insert chart';
    }
    tableToolsButton.toggleAttribute('data-selected', !!table);
    chartToolsButton.toggleAttribute('data-selected', !!chart);
    element('validation-tools-button').disabled = !available.setDropdown && !available.setValidation;
    element('rule-tools-button').disabled = blocked || !visible;
    grid.toggleAttribute('data-can-author', !blocked);
    for (const button of structureShortcuts) {
        const kind = button.dataset.structureCommand;
        if (tableTools.contains(button) && kind !== 'createTable') {
            button.disabled = !tableCommands.includes(kind);
            if (kind === 'toggleTableBandedRows') {
                const label = bandingLabel(!table?.showRowStripes);
                if (button.textContent !== label) button.textContent = label;
            }
        } else if (chartTools.contains(button) && kind !== 'addChart') {
            button.disabled = !chartAvailable ||
                (kind === 'updateChart' && !chartTarget.chart.id) ||
                (kind !== 'deleteChart' && !canOpenInteractiveWorksheetAction());
        } else {
            const sizing = kind === 'rowHeight' || kind === 'columnWidth' || kind === 'showRows' || kind === 'showColumns';
            button.disabled = blocked || (!visible && !sizing) || available[kind] === false;
        }
    }
    if (chart) paintChartSelection(chart, true);
}
