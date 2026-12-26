import { canAuthorStructure, canEditSelection, canWriteSheets, panelReview, sortRestriction } from './actions.js';
import { address } from './addresses.js';
import { chartTargetMatches } from './chart-model.js';
import {
    chartLegend, element, inspectorClose, removeNote, sortApply, sortDialog, sortForm, sortHeader, structureOpen,
    tableCreateHeaders, tableCreateName,
    tableCreateRange, tableRenameInput
} from './elements.js';
import {
    configureDropdown, configureHyperlink, configureNames, configureNote, configureValidation
} from './fields.js';
import { configureRule } from './rules.js';
import { session } from './session.js';
import { authoring, model, submission } from './state.js';
import {
    showFieldError, structureCommandLabels, structureFieldsChanged, updateStructureDraft
} from './structure-draft.js';
import { structureSurface } from './structure-surface.js';
import { tableCreationFields, tableNameError } from './tables.js';

const sortMessage = element('sort-message');

export function sortBody() {
    const selected = sortForm.elements.scope.value === 'selection';
    const range = selected ? authoring.sortTarget.range : authoring.sortTarget.expanded;
    return { ...range, top: range.top + Number(sortHeader.checked) };
}

export function showSortMessage(message) {
    sortMessage.textContent = message;
    sortMessage.hidden = !message;
}

export function configureSort() {
    if (!authoring.sortTarget) return;
    const reason = panelReview(authoring.sortTarget) || (!canEditSelection() || submission.conflictRequiresReload || session.recoveryMessage
        ? 'The worksheet changed. Close this panel and review the selection.'
        : sortRestriction(sortBody()));
    sortApply.disabled = Boolean(reason);
    showSortMessage(reason);
}

export function refreshPanelTarget() {
    if (authoring.applying) return;
    if (sortDialog.open) configureSort();
    if (structureOpen()) {
        const review = panelReview(authoring.target);
        const warning = structureSurface().review;
        if (warning.textContent !== review) {
            warning.textContent = review;
            warning.hidden = !review;
            configureStructure();
        }
    }
}

export function configureStructure() {
    // Returning focus to the grid can fire a pending change on a field after its panel closed.
    if (!authoring.target) return;
    const { kind, first, last, tableRange, chartTarget } = authoring.target;
    const { apply: structureApply, cancel: structureCancel, help: structureHelp, fields } = structureSurface();
    inspectorClose.disabled = authoring.applying;
    const singleTableCell = tableRange && address(first) === address(last);
    const locked = authoring.applying || authoring.stale || !canAuthorStructure() ||
        Boolean(chartTarget && !chartTargetMatches(chartTarget));
    for (const field of fields) {
        field.hidden = !field.dataset.commands.split(' ').includes(kind);
        field.disabled = field.hidden || (locked && kind !== 'defineName' && !authoring.target.link && !authoring.target.note);
    }
    const comparison = element('structure-comparison');
    comparison.hidden = kind !== 'addRule' || element('structure-rule-type').value !== 'comparison';
    comparison.disabled = locked || comparison.hidden;
    let tableInvalid = false;
    let tableDescription = '';
    if (kind === 'renameTable') {
        const name = tableRenameInput.value.trim();
        const error = tableNameError(name, authoring.target.table);
        showFieldError(tableRenameInput, error);
        tableInvalid = Boolean(error) || name === authoring.target.table.name;
    } else if (kind === 'createTable') {
        // Structure drafts track field values, so include the checkbox state in its value.
        tableCreateHeaders.value = String(tableCreateHeaders.checked);
        const { nameError, rangeError, headerError, headerRenames, rows, columns, header } = tableCreationFields();
        showFieldError(tableCreateRange, rangeError);
        showFieldError(tableCreateHeaders, headerError);
        showFieldError(tableCreateName, nameError);
        const warning = element('structureTableHeaderRenames');
        const renames = !rangeError && headerRenames?.length
            ? ['Duplicate headers will be renamed when you create the table.',
                ...headerRenames.map(({ address, oldName, newName }) =>
                    address + '  ' + JSON.stringify(oldName) + ' → ' + JSON.stringify(newName))].join('\n')
            : '';
        if (warning.textContent !== renames) warning.textContent = renames;
        warning.hidden = !renames;
        tableInvalid = Boolean(nameError || rangeError || headerError);
        tableDescription = rows
            ? rows + (rows === 1 ? ' row × ' : ' rows × ') + columns + (columns === 1 ? ' column. ' : ' columns. ') +
                (header ? 'Blank headers get names such as Column1.' : 'All rows are table data.')
            : 'Enter the cells to include in the table.';
    }
    const descriptions = {
        defineName: model.workbook.namedRanges.size ? 'Choose a name to go to its range.' : 'Choose where to use the name for this selection.',
        editName: 'Change the name or enter a new range on this worksheet. The scope stays the same.',
        setDropdown: 'Cells may be blank. Use up to 255 characters across all options, without commas.',
        deleteSheet: 'This will delete the entire worksheet and all its contents.',
        rowHeight: 'Enter 0 to hide the selected rows.',
        columnWidth: 'Enter 0 to hide the selected columns.',
        createTable: tableDescription,
        resizeTable: tableRange
            ? 'Keep ' + address(tableRange.first) + ' as the first cell of the table.'
            : 'Start the selection inside a table that can be resized.',
        setTableColumnFormula: 'Use arithmetic and columns in the same row, such as =[@Price]*[@Quantity].',
        addChart: element('structure-chart-type').value === 'pie'
            ? 'Use a header row, then one category column and one value column.'
            : 'Use a header row and a category column, followed by up to six value columns.',
        updateChart: 'Clear the title to remove it. Use the same number of cells in each range, up to 128.',
        positionChart: 'Enter the cells the chart should occupy, such as D3:I15.'
    };
    structureHelp.textContent = descriptions[kind] ?? '';
    structureHelp.hidden = !descriptions[kind];
    structureApply.hidden = false;
    structureCancel.textContent = (authoring.target.link ?? authoring.target.note)?.editable === false ? 'Close' : 'Cancel';
    structureApply.textContent = kind === 'addRule' ? 'Add rule' : structureCommandLabels[kind];
    structureApply.classList.toggle('worksheet-destructive', kind === 'deleteSheet');
    structureApply.disabled = locked || tableInvalid || Boolean(panelReview(authoring.target)) ||
        (kind === 'deleteSheet' && (!canWriteSheets() || model.workbook.sheets.length < 2)) ||
        (kind === 'resizeTable' && !tableRange) ||
        (kind === 'setTableColumnFormula' && (!singleTableCell || first.row === tableRange.first.row));
    if (kind === 'updateChart') {
        chartLegend.value = String(chartLegend.checked);
        structureApply.disabled ||= !structureFieldsChanged();
        structureApply.textContent = 'Apply changes';
    }
    if (kind === 'editRule') configureRule();
    if (authoring.target.link) configureHyperlink(authoring.target.link, locked);
    if (authoring.target.note) configureNote(authoring.target.note, locked);
    else removeNote.hidden = true;
    if (kind === 'defineName' || kind === 'editName') configureNames(locked);
    if (kind === 'setDropdown') configureDropdown();
    if (kind === 'setValidation') configureValidation();
    updateStructureDraft();
}
