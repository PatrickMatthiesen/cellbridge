import {
    canAuthorStructure, canEditSelection, canManageSheet, canOpenInteractiveWorksheetAction, canResizeAxis,
    selectionTarget, sheetNavigationReason
} from './actions.js';
import { columnName, gridBounds } from './addresses.js';
import { chartTargets } from './chart-model.js';
import { adjacentUnhideActions, autoFitAction, clearContentsAction } from './context-menu.js';
import {
    addSheetButton, autoSumButton, chartLayer, chartTools, copyCellsButton, currencyButton,
    decreaseDecimal, fillDown, fillRight, filterButton, filterClear, findButton, freezeFirstRow, freezePanes,
    grid, groupDigits, hyperlinkButton, increaseDecimal, inputNavigation, inputNavigationHelp, inspector, namesButton,
    nextInput, noteButton, numberFormat, pasteButtons, previousInput, removeAutoFilter, setAutoFilter,
    sheetMenuButton, sheetNameForm, sortAscending, sortDescending, structureShortcuts, tableTools,
    unfreezePanes
} from './elements.js';
import {
    containsValidation, hasValidationReferences, overlapsTable, rangeHasMerges, readOnlySheet, tableAt
} from './entries.js';
import { clearFilter } from './filter.js';
import { unsupportedSelectionEdges } from './format-controls.js';
import { bounds, hasHiddenColumns, hasHiddenRows, hasVisibleSelection } from './geometry.js';
import { namedRangeLocation } from './names.js';
import { session } from './session.js';
import { goToRange, sheetActions, switchSheet, tabFor } from './sheets.js';
import { authoring, cursor, gesture, inputState, model, submission } from './state.js';
import { tableRangeConflict } from './tables.js';

function worksheetCommandReason(node) {
    if (!node.disabled) return;
    if (!model.sheet) return 'No worksheet is open.';
    if (authoring.applying || submission.changes) return 'Wait for the save to finish.';
    if (!inspector.hidden) return sheetNavigationReason();
    if (node === unfreezePanes && !model.sheet.layout?.frozenRows && !model.sheet.layout?.frozenColumns)
        return 'No panes are frozen.';
    if (node === fillDown && canEditSelection()) return 'Select at least two rows.';
    if (node === fillRight && canEditSelection()) return 'Select at least two columns.';
    const kind = node.dataset.structureCommand;
    if (cursor.filterView && (node.id === 'rule-tools-button' || node.closest('#rule-tools') ||
        chartTools.contains(node) || kind === 'addChart' || kind === 'setValidation' || kind === 'setDropdown'))
        return 'Clear the filter view first.';
    if (kind === 'showRows' && !hasHiddenRows) return 'No rows are hidden.';
    if (kind === 'showColumns' && !hasHiddenColumns) return 'No columns are hidden.';
    if (kind === 'editRule' && !model.sheet.conditionalFormats?.editable.length)
        return 'This sheet has no conditional formatting rules you can edit here.';
    if ((node === addSheetButton || node === sheetMenuButton) && !sheetNameForm.hidden)
        return 'Finish naming the worksheet first.';
    if (kind || node === hyperlinkButton || node === noteButton || node.closest('#view-tools, #saved-filter-tools, .sheet-actions')) {
        if (readOnlySheet(model.sheet) || !model.workbook.canWrite) return 'This worksheet is read-only.';
        if (submission.conflictRequiresReload || session.recoveryMessage) return 'Reopen the workbook to continue editing.';
        if (inputState.edit && inputState.edit.sheet !== model.sheet.name) return 'Finish editing the formula first.';
        if (!hasVisibleSelection()) return 'Select visible cells.';
    }
    if (node.id === 'clear-auto-filter-criteria') {
        if (cursor.filterView) return 'Clear the personal filter view first.';
        if (model.peerRefreshPending) return 'Wait for the latest worksheet changes.';
        return 'Open this worksheet in Excel to change its saved filters.';
    }
    if (node === setAutoFilter || node === removeAutoFilter) {
        if (cursor.filterView) return 'Clear the filter view first.';
        if (!model.sheet.layout?.canEditAutoFilter) return 'Open this worksheet in Excel to change its filter arrows.';
        if (node === setAutoFilter) return tableRangeConflict(bounds(), true) || 'Select a new range with headers and data rows.';
    }
    if (['insertRow', 'deleteRow', 'insertColumn', 'deleteColumn'].includes(kind) && model.workbook.sheets.some(hasValidationReferences))
        return 'A validation list references worksheet cells. Insert or delete rows and columns in Excel.';
    if (kind === 'setValidation') {
        if (!model.sheet.layout?.canEditValidations) return 'Open this worksheet in Excel to change data validation.';
        if (containsValidation(bounds())) return 'Select one cell in an editable rule or its entire range.';
        return 'Choose up to 10,000 editable cells.';
    }
    if (kind === 'border' && unsupportedSelectionEdges.size) return 'This selection contains a read-only border edge.';
    if (model.sheet.validations.length) {
        if (['merge', 'split', 'border', 'createTable'].includes(kind) && containsValidation(bounds()))
            return 'Select cells outside the validated inputs.';
        if (tableTools.contains(node) && kind !== 'styleTable' && kind !== 'toggleTableBandedRows') {
            const table = tableAt(selectionTarget().first);
            if (table && containsValidation(gridBounds(table.range)))
                return 'This table contains validated inputs. You can still change its style.';
        }
        if (kind === 'setDropdown' && !model.sheet.layout.canEditDropdowns)
            return 'Open this worksheet in Excel to change data validation.';
        if (kind === 'setDropdown' && containsValidation(bounds()))
            return 'Select one dropdown or a range without validation rules.';
        if ((node === sortAscending || node === sortDescending) && containsValidation(bounds()))
            return 'Select a sort range without validated inputs.';
        if ((node === autoSumButton || node === pasteButtons.formatting || node.closest('#formatting, #format-tools, #number-tools, #alignment') ||
            [numberFormat, currencyButton, groupDigits, increaseDecimal, decreaseDecimal].includes(node)) &&
            containsValidation(bounds())) return 'Validated inputs accept values only.';
    }
    if (node === hyperlinkButton) return 'Select one editable cell with content.';
    if (node === noteButton) return model.sheet.canEditNotes ? 'Select one cell.' : 'Notes are read-only.';
    if (node === freezePanes) return 'Select a cell below or to the right of A1.';
    if ((kind === 'addChart' || kind === 'createTable') && cursor.selectedChart)
        return 'Select worksheet cells first.';
    if (kind === 'merge' || kind === 'split' || kind === 'createTable') {
        if (kind === 'split') return 'Select merged cells.';
        if (rangeHasMerges(model.sheet, bounds())) return 'Unmerge the selected cells first.';
        if (overlapsTable(selectionTarget())) return 'Select cells outside a table.';
        if (kind === 'merge') return 'Select at least two cells.';
    }
    if (kind === 'addChart') return 'Select a header row, categories and values.';
    if (kind === 'updateChart' && cursor.selectedChart && !chartTargets.get(chartLayer.querySelector('.chart-selected'))?.chart.id)
        return 'Open this chart in Excel to change its settings.';
    if (kind === 'hideRows') return 'Keep at least one row visible.';
    if (kind === 'hideColumns') return 'Keep at least one column visible.';
    if (kind === 'renameTableHeader') return 'Select an editable table header.';
    if (kind === 'clearTableColumnFormula') return 'Select one data cell in a calculated table column.';
    if (tableTools.contains(node)) return 'Select a cell in a table.';
    if (chartTools.contains(node)) return 'Select a chart.';
}

function workbookNavigation(items) {
    const navigationReason = !sheetNameForm.hidden ? 'Finish naming the worksheet first.'
        : authoring.applying ? 'Wait for the save to finish.' : undefined;
    const sheetReason = navigationReason ?? sheetNavigationReason();
    for (const { name } of model.workbook.sheets) {
        items.push({
            id: 'sheet:' + name, label: name, description: name === model.sheet.name ? 'Current worksheet' : 'Worksheet',
            aliases: 'go to sheet tab', icon: 'sheet', navigate: true, disabled: !!sheetReason, reason: sheetReason,
            run() {
                if (sheetNameForm.hidden && switchSheet(name, true) && !inputState.edit) grid.focus({ preventScroll: true });
            }
        });
    }
    for (const [key, item] of model.workbook.namedRanges) {
        const reason = item.sheet && item.sheet !== model.sheet.name ? sheetReason : navigationReason;
        items.push({
            id: 'range:' + key, label: item.name, description: namedRangeLocation(item), aliases: 'go to named range',
            icon: 'range', navigate: true, disabled: !!reason, reason,
            run() {
                const target = model.workbook.namedRanges.get(key);
                if (target && sheetNameForm.hidden) goToRange(target.cells, target.sheet);
            }
        });
    }
}

function worksheetCommands(items) {
    const sheet = model.sheet.name;
    const manage = sheetNameForm.hidden && canManageSheet(sheet);
    const reason = worksheetCommandReason(addSheetButton);
    for (const action of sheetActions(sheet, tabFor(sheet))) {
        if (!action) continue;
        items.push({
            id: action.id, label: action.direction ? 'Move worksheet ' + action.direction : action.label,
            description: sheet, aliases: action.id === 'duplicateSheet' ? 'copy sheet tab' : 'sheet tab',
            icon: action.direction ? 'arrow' : action.destructive ? 'delete' : action.id === 'duplicateSheet' ? 'copy' : 'edit',
            disabled: !manage || !!action.disabled, reason: reason ?? action.title,
            run() {
                if (sheetNameForm.hidden && model.sheet?.name === sheet && !action.disabled) action.run();
            }
        });
    }
}

function cellCommands(items, target) {
    const visible = hasVisibleSelection() && !cursor.selectedChart;
    const blocked = !canOpenInteractiveWorksheetAction() || !!gesture.chartDrag || !visible;
    const reason = !canAuthorStructure() ? 'Worksheet editing is unavailable.'
        : !visible ? 'Select visible cells.' : inputState.edit ? 'Finish editing the cell first.'
        : blocked ? 'Finish the current action first.' : undefined;
    for (const axis of ['column', 'row']) {
        const index = cursor.active[axis];
        const description = axis === 'row' ? 'Row ' + (index + 1) : 'Column ' + columnName(index);
        const fit = visible && canResizeAxis() && !gesture.axisResize && !gesture.chartDrag;
        items.push({ ...autoFitAction(axis, index), description, icon: axis,
            disabled: !fit, reason: fit ? undefined : reason });
        if (visible && !cursor.filterView) for (const action of adjacentUnhideActions(axis, index))
            items.push({ ...action, description, icon: axis, disabled: blocked, reason });
    }
    const clear = clearContentsAction(target);
    items.push({ ...clear, icon: 'delete', aliases: 'erase delete values', disabled: blocked || clear.disabled,
        reason: reason ?? clear.title ?? (clear.disabled ? 'Select cells with editable content.' : undefined) });
    if (cursor.filterView) items.push({ id: filterClear.id, label: 'Clear filter view', icon: 'filter',
        disabled: filterClear.disabled, reason: filterClear.disabled ? filterClear.title : undefined, run: clearFilter });
    if (!inputNavigation.hidden) {
        for (const button of [nextInput, previousInput]) {
            items.push({ id: button.id, label: button.getAttribute('aria-label'), icon: 'arrow',
                shortcut: button === nextInput ? 'Tab' : 'Shift+Tab', disabled: button.disabled,
                reason: button.disabled ? inputNavigationHelp.textContent : undefined, run: () => button.click() });
        }
    }
}

export function bindCommands() {
    document.addEventListener('editorcommands', ({ detail }) => {
        detail.reason = worksheetCommandReason;
        if (!model.sheet) return;
        const { items, suggested } = detail;
        const target = selectionTarget();
        workbookNavigation(items);
        worksheetCommands(items);
        cellCommands(items, target);

        const control = kind => structureShortcuts.find(button => button.dataset.structureCommand === kind);
        if (readOnlySheet(model.sheet)) suggested.push(findButton, filterButton, 'zoom-in', 'download-copy');
        else if (cursor.selectedChart) suggested.push(control('updateChart'), control('positionChart'), control('deleteChart'));
        else if (!inputNavigation.hidden && !nextInput.disabled && containsValidation(bounds()))
            suggested.push(control('setValidation'), nextInput.id, previousInput.id);
        else if (tableAt(target.first)) {
            if (!control('clearTableColumnFormula').disabled) suggested.push(control('clearTableColumnFormula'));
            if (!control('renameTable').disabled) suggested.push(control('renameTable'));
            if (!control('resizeTable').disabled) suggested.push(control('resizeTable'));
            suggested.push(control('styleTable'), control('toggleTableBandedRows'), filterButton);
        } else if (target.first.row !== target.last.row || target.first.column !== target.last.column) {
            if (containsValidation(bounds())) suggested.push(filterButton, autoSumButton);
            else suggested.push(control('createTable'), filterButton, autoSumButton, control('merge'));
        } else suggested.push(hyperlinkButton.disabled ? filterButton : hyperlinkButton,
            noteButton.disabled ? autoSumButton : noteButton, 'autoFit-column', freezePanes.disabled ? freezeFirstRow : freezePanes);
        suggested.push(copyCellsButton, namesButton);
    });
}
