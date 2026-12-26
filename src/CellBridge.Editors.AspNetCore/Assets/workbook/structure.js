import {
    canAuthorStructure, canEditHeader, canManageNames, canNameSelection, canOpenWorksheetAction, panelReview,
    panelSelection, selectedHyperlink, selectedNote, selectionTarget, tableActions, validationTarget,
    worksheetActionAvailable, writableSheet
} from './actions.js';
import { address, columnCount, gridRange, parseAddress, rangeAddress, rowCount } from './addresses.js';
import { chartIdentity, chartPositionBox, chartTargetMatches, occupiedChartRange } from './chart-model.js';
import { updateControls, updateDirectLink, updateSheetActions } from './controls.js';
import { setNotice } from './draft.js';
import {
    chartFields, chartLayer, dropdownOptions, editor, element, grid, hyperlinkAddress, hyperlinkKind,
    hyperlinkSheet, hyperlinkUrl, nameList, namesButton, noteText, openHyperlink, rangeAddressInput, rangeName,
    rangeScope, inspector, inspectorClose, structureDialog, structureOpen, tableCreateHeaders,
    tableCreateName, tableCreateRange, tableRenameInput
} from './elements.js';
import { conditionalRangeContains, containsValidation, tableAt } from './entries.js';
import {
    chartChanges, dropdownError, namedRangeFields, prepareChartFields, prepareValidation, validationFields
} from './fields.js';
import { updateFormatControls } from './format-controls.js';
import { tableStyles } from './format.js';
import { beginEdit, finishSelectionEdit } from './formulas.js';
import { displayedSizes, hasVisibleSelection, maximumAxisSize } from './geometry.js';
import { visibleRangeRect } from './grid-view.js';
import { noteError, safeWebAddress } from './index-workbook.js';
import { internalDestination, namedRangeLocation } from './names.js';
import { renderedCell } from './paint.js';
import { configureStructure } from './panels.js';
import { reveal, revealChart } from './render.js';
import { keepSizeWithEdits, recordDimensions, setAxisVisibility } from './resize.js';
import { prepareRule, removeRule, resetRule, ruleChanges, ruleFields, ruleList } from './rules.js';
import { session } from './session.js';
import { goToRange, tabFor } from './sheets.js';
import { authoring, cursor, model, submission } from './state.js';
import {
    keepStructureOpen, prefillStructureInput, ruleLabel, showStructureMessage,
    structureCommandLabels, structureDefaults, structureFieldsChanged, updateStructureDraft
} from './structure-draft.js';
import { runStructure } from './structure-save.js';
import { closeStructure, dialogSurface, inspectorSurface, structureSurface } from './structure-surface.js';
import { suggestedTableRange, tableCreationFields, tableNameError } from './tables.js';

function renderNamedRanges() {
    const { sheet, selection, editable } = authoring.target;
    const matches = item => item.sheet === sheet && item.range === selection;
    const names = [...model.workbook.namedRanges.values()].sort((a, b) =>
        matches(b) - matches(a) || a.name.localeCompare(b.name) || a.sheet.localeCompare(b.sheet));
    nameList.replaceChildren();
    for (const item of names) {
        const row = document.createElement('div');
        row.dataset.nameSheet = item.sheet;
        row.dataset.nameScope = item.local ? 'sheet' : 'workbook';
        const go = document.createElement('button');
        go.type = 'button';
        const location = document.createElement('span');
        location.textContent = namedRangeLocation(item);
        go.append(item.name, location);
        const available = () => structureDialog.open && !authoring.applying && !authoring.stale &&
            !structureFieldsChanged() && !panelReview(authoring.target);
        function visit(editing) {
            if (!available() || (editing && (submission.changes || !canManageNames()))) return;
            structureDialog.close();
            goToRange(item.cells, item.sheet);
            if (editing && model.sheet.name === item.sheet && canManageNames())
                openStructure('editName', { ...selectionTarget(), originalName: item, editable: true }, { anchor: namesButton });
        }
        go.addEventListener('click', () => visit(false));
        row.append(go);
        if (canManageNames() && writableSheet(item.sheet)) {
            const edit = document.createElement('button');
            edit.type = 'button';
            edit.dataset.editName = item.name;
            edit.textContent = 'Edit';
            edit.setAttribute('aria-label', 'Edit name ' + item.name + ', ' + location.textContent);
            edit.addEventListener('click', () => visit(true));
            row.append(edit);
        }
        if (editable && matches(item)) {
            const remove = document.createElement('button');
            remove.type = 'button';
            remove.dataset.removeName = item.name;
            remove.textContent = 'Remove';
            remove.setAttribute('aria-label', 'Remove name ' + item.name + ', ' + location.textContent);
            remove.addEventListener('click', () => {
                if (!available() || submission.changes || !canNameSelection()) return;
                void runStructure({ kind: 'removeName', sheet, range: selection, name: item.name,
                    ...(item.local && { type: 'sheet' }) }, { fromForm: true });
            });
            row.append(remove);
        }
        nameList.append(row);
    }
    nameList.scrollTop = 0;
}

function prepareStructureFields() {
    const { kind, first, last, tableRange } = authoring.target;
    if (kind === 'editRule') {
        const rules = authoring.target.rules;
        ruleList.replaceChildren(...rules.map(rule => new Option(ruleLabel(rule), rule.priority)));
        prepareRule(rules.find(rule => conditionalRangeContains(rule, cursor.active.row, cursor.active.column)) ?? rules[0]);
    } else if (kind === 'defineName' || kind === 'editName') {
        const { originalName } = authoring.target;
        prefillStructureInput(rangeName, originalName?.name ?? '');
        prefillStructureInput(rangeScope, originalName?.local ? 'sheet' : 'workbook');
        prefillStructureInput(rangeAddressInput, originalName?.range ?? '');
        if (originalName) nameList.replaceChildren();
        else renderNamedRanges();
    } else if (kind === 'setDropdown') {
        prefillStructureInput(dropdownOptions, authoring.target.rule?.choices.join('\n') ?? '');
    } else if (kind === 'setValidation') {
        prepareValidation(authoring.target.rule);
    } else if (kind === 'setHyperlink') {
        const { url, internal, allowWeb } = authoring.target.link;
        hyperlinkSheet.replaceChildren(...model.workbook.sheets.map(({ name }) => new Option(name, name)));
        prefillStructureInput(hyperlinkKind, allowWeb ? 'web' : 'internal');
        prefillStructureInput(hyperlinkUrl, url ?? '');
        prefillStructureInput(hyperlinkSheet, internal?.targetSheet ?? model.sheet.name);
        prefillStructureInput(hyperlinkAddress, internal ? address(internal.target) : '');
    } else if (kind === 'setNote') {
        prefillStructureInput(noteText, authoring.target.note.text ?? '');
    } else if (kind === 'rowHeight' || kind === 'columnWidth') {
        const isRow = kind === 'rowHeight';
        const layout = model.sheet.layout;
        const size = element('structure-size');
        element('structure-size-label').textContent = isRow ? 'Height in points' : 'Width in Excel characters';
        size.max = maximumAxisSize[isRow ? 'row' : 'column'];
        prefillStructureInput(size, isRow
            ? displayedSizes('row')?.[first.row + 1] ?? layout?.defaultRowHeight ?? 15
            : displayedSizes('column')?.[first.column + 1] ?? layout?.defaultColumnWidth ?? 8.43);
    } else if (kind === 'renameTable') {
        prefillStructureInput(tableRenameInput, authoring.target.table.name);
    } else if (kind === 'styleTable' && tableStyles.has(authoring.target.table?.style)) {
        prefillStructureInput(element('structure-table-style'), authoring.target.table.style);
    } else if (kind === 'resizeTable' && tableRange) {
        const resizeEnd = address(first) === address(tableRange.first) && address(first) !== address(last)
            ? last : tableRange.last;
        prefillStructureInput(element('structure-table-range'), rangeAddress(tableRange.first, resizeEnd));
    } else if (kind === 'createTable') {
        prefillStructureInput(tableCreateRange, suggestedTableRange(first, last));
        prefillStructureInput(tableCreateHeaders, String(tableCreateHeaders.checked));
    } else if (kind === 'setTableColumnFormula') {
        prefillStructureInput(element('structure-column-formula'), model.sheet.cells.get(address(first))?.formula ?? '');
    } else if (kind === 'updateChart') {
        prepareChartFields(authoring.target.chartTarget.chart);
    } else if (kind === 'positionChart') {
        const input = element('structure-chart-range');
        const occupied = occupiedChartRange(authoring.target.chartTarget.chart);
        prefillStructureInput(input, rangeAddress(occupied.first, occupied.last));
        input.value = rangeAddress(first, last);
    }
    configureStructure();
}

export function startStructure(kind, target = selectionTarget(), anchor) {
    if (kind === 'renameTableHeader') {
        if (canOpenWorksheetAction() && finishSelectionEdit() && canEditHeader(address(cursor.active)) && beginEdit(editor))
            editor.select();
        return;
    }
    if (kind === 'hideRows' || kind === 'hideColumns' || kind === 'showRows' || kind === 'showColumns') {
        const axis = kind.endsWith('Rows') ? 'row' : 'column';
        if (kind.startsWith('hide')) setAxisVisibility(axis, 'hide', target.first[axis], target.last[axis]);
        else setAxisVisibility(axis, 'unhide', 0, (axis === 'row' ? rowCount : columnCount) - 1);
        return;
    }
    if (!['insertRow', 'insertColumn', 'deleteRow', 'deleteColumn', 'merge', 'split', 'toggleTableTotals',
        'toggleTableBandedRows', 'clearTableColumnFormula', 'deleteTable', 'clearRules'].includes(kind)) {
        openStructure(kind, target, { anchor });
        return;
    }
    if (!canOpenWorksheetAction() || !finishSelectionEdit()) return;
    if (kind === 'toggleTableBandedRows' || kind === 'clearTableColumnFormula') {
        const table = tableAt(target.first);
        if (!table || !tableActions(table, target).includes(kind)) return;
        const action = kind === 'toggleTableBandedRows' ? { kind: 'styleTable', bandedRows: !table.showRowStripes } : { kind };
        void runStructure({ ...action, sheet: model.sheet.name, range: address(target.first) },
            { tableTarget: { ...target, kind, table } });
        return;
    }
    const range = rangeAddress(target.first, target.last);
    if (kind === 'merge' && !range.includes(':')) {
        setNotice('Select at least two cells to merge.');
        return;
    }
    void runStructure({ kind, sheet: model.sheet.name, range });
}

export function openStructure(kind, target = selectionTarget(), { chartTarget, anchor } = {}) {
    const cellAction = kind === 'setHyperlink' || kind === 'setNote';
    const names = kind === 'defineName' || kind === 'editName';
    if (!worksheetActionAvailable() || (!cellAction && !names && !canAuthorStructure()) || !finishSelectionEdit()) return;
    if (cursor.filterView && (kind === 'addRule' || kind === 'addChart')) return setNotice('Clear the filter view first.');
    if (kind === 'defineName') target = { ...selectionTarget(), editable: canNameSelection() };
    if (kind === 'editRule') {
        const rules = model.sheet.conditionalFormats?.editable;
        if (!rules?.length || cursor.selectedChart || cursor.filterView || model.peerRefreshPending || !hasVisibleSelection()) return;
        target = { ...target, rules };
    }
    if (kind === 'setDropdown' || kind === 'setValidation') {
        target = validationTarget(kind === 'setDropdown');
        if (!target) return;
    }
    const link = kind === 'setHyperlink' ? selectedHyperlink() : undefined;
    const note = kind === 'setNote' ? selectedNote() : undefined;
    if (cellAction && (link ?? note)?.range !== rangeAddress(target.first, target.last)) return;
    if (kind === 'positionChart' || kind === 'updateChart') {
        if (!chartTarget || !chartTargetMatches(chartTarget) || (kind === 'updateChart' && !chartTarget.chart.id)) return;
        anchor = chartLayer.querySelector('.chart-selected');
    }
    const { first, last } = target;
    const table = tableAt(first);
    if (kind === 'renameTable' && !table) return;
    const tableRange = table && {
        first: { row: table.range.startRow - 1, column: table.range.startColumn - 1 },
        last: { row: table.range.endRow - 1, column: table.range.endColumn - 1 }
    };
    authoring.target = { ...panelSelection(), anchor, kind, sheet: model.sheet.name, ...target,
        table, tableRange, chartTarget, link, note };
    authoring.stale = false;
    const surface = structureSurface();
    surface.form.reset();
    surface.heading.textContent = kind === 'defineName' ? 'Named ranges' : kind === 'setDropdown' && target.rule ? 'Edit dropdown' :
        kind === 'editRule' || kind === 'addRule' ? 'Conditional formatting' : (link ?? note)?.label ?? structureCommandLabels[kind];
    surface.review.textContent = '';
    surface.review.hidden = true;
    surface.selection.textContent = kind === 'createTable' || kind === 'deleteSheet' ? model.sheet.name :
        model.sheet.name + ' · ' + (chartTarget?.title ?? rangeAddress(first, last));
    for (const input of surface.inputs) structureDefaults.set(input, input.value);
    setNotice();
    showStructureMessage('');
    prepareStructureFields();
    updateDirectLink();
    if (surface === inspectorSurface) {
        inspector.hidden = false;
        inspector.querySelector('.inspector-content').scrollTop = 0;
        if (kind === 'updateChart') revealChart(anchor);
        else if (kind === 'setValidation' || kind === 'addRule') reveal(cursor.active);
        updateFormatControls();
        updateControls();
    } else {
        structureDialog.classList.toggle('note-panel', Boolean(note));
        if (note) {
            reveal(cursor.active);
            anchor = renderedCell(cursor.active) ?? grid;
        }
        anchor ??= renderedCell(cursor.active) ?? grid;
        if (names && anchor === namesButton) {
            anchor = window.CellBridgeRibbon?.anchor(namesButton) ?? namesButton;
            if (anchor === namesButton) anchor = namesButton.parentElement;
        }
        window.CellBridgePanel.open(structureDialog, anchor, {
            side: grid.contains(anchor) ? 'right' : 'bottom',
            avoid: names || kind === 'createTable' || kind === 'renameTable' || kind === 'resizeTable'
                ? () => visibleRangeRect(first, last) : undefined,
            keepOpen: keepStructureOpen
        });
    }
    updateStructureDraft();
    const input = link ? link.allowWeb ? hyperlinkUrl : hyperlinkAddress :
        surface.form.querySelector('fieldset:not([hidden]) :is(input, select, textarea):enabled');
    const firstName = names ? nameList.querySelector('button:enabled') : null;
    (input ?? firstName ?? surface.cancel).focus();
    if (note?.editable) noteText.setSelectionRange(noteText.value.length, noteText.value.length);
    else if (note) noteText.setSelectionRange(0, 0);
    else input?.select?.();
}

function structureEdit() {
    const { kind, sheet, first, last, tableRange, chartTarget } = authoring.target;
    let range = rangeAddress(first, last);
    if (kind === 'editRule') {
        const { error, range, rule } = ruleChanges();
        if (error) throw new Error(error);
        return { kind, sheet, range, rule };
    }
    if (kind === 'updateChart') {
        if (!chartTargetMatches(chartTarget)) throw new Error('Select the chart again before editing it.');
        return { kind, sheet, range: '', chart: chartChanges(chartTarget.chart) };
    }
    if (kind === 'setValidation') {
        const { validation, error } = validationFields();
        if (error) throw new Error(error);
        return { kind, sheet, range, validation };
    }
    if (kind === 'defineName' || kind === 'editName') {
        const { command, nameError, addressError } = namedRangeFields();
        if (nameError || addressError || !command) throw new Error(nameError || addressError || 'Change the name or range.');
        return command;
    }
    if (kind === 'setDropdown') {
        const name = dropdownOptions.value;
        const error = dropdownError(name);
        if (error) throw new Error(error);
        return { kind, sheet, range, name };
    }
    if (kind === 'deleteSheet') return { kind, sheet, range: 'A1' };
    if (kind === 'setNote') {
        const error = noteError(noteText.value);
        if (error) throw new Error(error);
        return { kind, sheet, range, name: noteText.value };
    }
    if (kind === 'setHyperlink') {
        if (hyperlinkKind.value === 'internal') {
            const { link, error } = internalDestination(hyperlinkSheet.value, hyperlinkAddress.value);
            if (error) throw new Error(error);
            return { kind: 'setInternalLink', sheet, range, link };
        }
        if (!safeWebAddress(hyperlinkUrl.value)) throw new Error('Enter a full HTTP or HTTPS address.');
        return { kind, sheet, range, name: hyperlinkUrl.value };
    }
    if (kind === 'renameTable') {
        const name = tableRenameInput.value.trim();
        const error = tableNameError(name, authoring.target.table);
        if (error) throw new Error(error);
        return { kind, sheet, range: address(first), name };
    }
    if (kind === 'createTable') {
        const fields = tableCreationFields();
        const error = fields.rangeError || fields.headerError || fields.nameError;
        if (error) throw new Error(error);
        return { kind, sheet, range: fields.range, header: fields.header, ...(fields.name && { name: fields.name }),
            ...(fields.header && { headerRenames: fields.headerRenames }) };
    }
    const formData = new FormData(structureSurface().form);
    if (kind === 'resizeTable') {
        const positions = formData.get('range').split(':').map(parseAddress);
        const [start, end] = positions;
        if (positions.length !== 2 || !start || !end || !tableRange ||
            address(start) !== address(tableRange.first) || end.row < start.row || end.column < start.column) {
            throw new Error('Enter a range that starts at ' + address(tableRange.first) + ', with the last cell at or below and to the right of it.');
        }
        if (containsValidation({ top: start.row, left: start.column, bottom: end.row, right: end.column }))
            throw new Error('Choose a range outside the validated inputs.');
        range = rangeAddress(start, end);
    } else if (kind === 'positionChart') {
        if (!chartTarget || !chartTargetMatches(chartTarget)) {
            throw new Error('Select the chart again before positioning it.');
        }
        const positions = formData.get('range').split(':').map(parseAddress);
        const [start, end] = positions;
        if (positions.length !== 2 || !start || !end || !chartPositionBox({ first: start, last: end })) {
            throw new Error('Enter a range in ' + gridRange +
                ' that starts in a visible cell and spans at least 2 columns, 3 rows, and 132 by 100 pixels at 100% zoom.');
        }
        range = rangeAddress(start, end);
        const occupied = occupiedChartRange(chartTarget.chart);
        if (range === rangeAddress(occupied.first, occupied.last)) {
            throw new Error('Enter a different range to position the chart.');
        }
        return { kind, sheet, range, ...chartIdentity(chartTarget) };
    }

    const command = { kind, sheet, range };
    for (const field of ['name', 'type', 'operator', 'color', 'size', 'value']) {
        const value = formData.get(field)?.trim();
        if (!value) continue;
        command[field] = field === 'size' || field === 'value' ? Number(value)
            : field === 'color' ? value.toUpperCase() : value;
    }
    if (kind === 'addChart') {
        const dataRows = last.row - first.row;
        const values = last.column - first.column;
        if (dataRows < 1 || dataRows > 128 || values < 1 || values > (command.type === 'pie' ? 1 : 6)) {
            throw new Error('Select a header row, 1 to 128 data rows, a category column, and ' +
                (command.type === 'pie' ? 'one value column.' : 'one to six value columns.'));
        }
    }
    return command;
}

function applyStructure(event) {
    event.preventDefault();
    const surface = structureSurface();
    if (!structureOpen() || event.target !== surface.form || authoring.applying || surface.apply.disabled || !canAuthorStructure() ||
        panelReview(authoring.target) || submission.changes) return;
    let command;
    try {
        command = structureEdit();
    } catch (error) {
        showStructureMessage(error.message);
        return;
    }
    if ((command.kind === 'rowHeight' || command.kind === 'columnWidth') && keepSizeWithEdits(command.size)) {
        const axis = command.kind === 'rowHeight' ? 'row' : 'column';
        const { first, last } = authoring.target;
        if (recordDimensions(axis, first[axis], last[axis], command.size)) structureDialog.close();
        else showStructureMessage('Resize fewer rows or columns, or save your pending changes first.');
        return;
    }
    void runStructure(command, { fromForm: true, chartTarget: authoring.target.chartTarget,
        tableTarget: command.kind === 'renameTable' ? authoring.target : undefined });
}

export function bindStructure() {
    resetRule.addEventListener('click', () => {
        prepareRule(authoring.target.rule);
        showStructureMessage('');
        configureStructure();
        ruleList.focus();
    });
    removeRule.addEventListener('click', () => {
        if (inspector.hidden || authoring.target.kind !== 'editRule' || removeRule.disabled ||
            panelReview(authoring.target) || submission.changes) return;
        const { sheet, rule } = authoring.target;
        void runStructure({ kind: 'removeRule', sheet, range: '', rule: { id: rule.priority } }, { fromForm: true });
    });

    for (const { form, cancel, container } of [dialogSurface, inspectorSurface]) {
        form.addEventListener('submit', applyStructure);
        form.addEventListener('input', updateStructureDraft);
        form.addEventListener('change', updateStructureDraft);
        cancel.addEventListener('click', () => {
            if (authoring.applying || container !== structureSurface().container) return;
            closeStructure();
            updateStructureDraft();
        });
        container.addEventListener('close', finishStructure);
    }
    dialogSurface.form.addEventListener('input', updateSheetActions);
    dialogSurface.form.addEventListener('change', updateSheetActions);
    dialogSurface.form.addEventListener('keydown', event => {
        if (event.defaultPrevented || event.isComposing || event.key !== 'Enter' || event.altKey || event.ctrlKey ||
            event.metaKey || authoring.target?.kind !== 'createTable' ||
            ![tableCreateRange, tableCreateHeaders, tableCreateName].includes(event.target)) return;
        event.preventDefault();
        if (!event.repeat && !dialogSurface.apply.disabled) dialogSurface.form.requestSubmit(dialogSurface.apply);
    });
    for (const id of ['structure-chart-type', 'structure-rule-type']) {
        element(id).addEventListener('change', configureStructure);
    }
    for (const field of [tableCreateRange, tableCreateHeaders, tableCreateName, tableRenameInput, element('hyperlink-fields'),
        noteText, element('named-range-fields'), dropdownOptions, element('validation-fields'), chartFields, ruleFields]) {
        field.addEventListener('input', configureStructure);
        field.addEventListener('change', configureStructure);
    }
    inspectorClose.addEventListener('click', () => inspectorSurface.cancel.click());
    document.addEventListener('keydown', event => {
        if (inspector.hidden || event.key !== 'Escape' || event.defaultPrevented || event.isComposing ||
            event.target !== grid && !inspector.contains(event.target)) return;
        event.preventDefault();
        inspectorSurface.cancel.click();
    });
    structureDialog.addEventListener('cancel', event => {
        if (authoring.applying) event.preventDefault();
    });
}

function finishStructure(event) {
    if (structureOpen()) return;
    if (event.target === inspector) updateFormatControls();
    const target = authoring.target;
    authoring.target = undefined;
    if (target?.kind === 'defineName') nameList.replaceChildren();
    openHyperlink.removeAttribute('href');
    updateStructureDraft();
    session.changed();
    updateControls();
    if (!target || event.target === structureDialog && window.CellBridgePanel.redirected(structureDialog)) return;
    if (target.kind === 'deleteSheet') {
        (target.anchor?.isConnected ? target.anchor : tabFor(model.sheet.name))?.focus({ preventScroll: true });
        return;
    }
    const chart = target.chartTarget && chartLayer.querySelector('.chart-selected');
    (chart ? chart.querySelector('.chart-select') : grid).focus({ preventScroll: true });
}
