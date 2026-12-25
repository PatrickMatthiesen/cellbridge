import { drafts, editing } from '../access.js';
import { authoring, cellMargins, linkDialog, objects, tableActions } from '../controls.js';
import { sync } from '../session.js';

export const tableProperties = new Set(['rowHeader', 'rowCantSplit', 'tableAlign', 'cellVerticalAlign', 'cellMargins']);
export const tableStructureActions = ['rowBefore', 'rowAfter', 'columnBefore', 'columnAfter', 'deleteRow', 'deleteColumn', 'split'];

export function unavailableTableActions({ table, cell, row, column }) {
    const index = table.tableIndex ?? 0;
    const cellsWithTables = Array.from(cell.closest('table').querySelectorAll(`[data-table-index="${index}"]:not([inert] *)`))
        .filter(cell => cell.querySelector(':scope > .word-table'));
    const nested = 'Contains a nested table.';
    return {
        rowHeader: table.rows.slice(0, row).some(previous => !previous.header) &&
            'Repeat the preceding rows as headers first.',
        deleteTable: cellsWithTables.length !== 0 && nested,
        deleteRow: table.rows.length <= 1 ? 'Keep at least one row.' :
            cellsWithTables.some(cell => Number(cell.dataset.row) === row) && nested,
        deleteColumn: table.columns.length <= 1 ? 'Keep at least one column.' : cellsWithTables.some(cell =>
            column >= Number(cell.dataset.column) && column < Number(cell.dataset.column) + cell.colSpan) && nested,
        insertNested: table.canInsertNestedTable !== true && 'This table does not support nested tables.',
        split: cell.rowSpan < 2 && cell.colSpan < 2 && 'Select a merged cell.',
        merge: (cellsWithTables.includes(cell) || cell.rowSpan > 1 || cell.colSpan > 1 ||
            (table.rows.length - row < 2 && table.columns.length - column < 2)) &&
            'Select an unmerged cell with space below or to the right and no nested table.',
    };
}

export function directTableAction(action) {
    // The server records an undo step for each table edit, including the first
    // edit after opening a document. Confirm deletions if Undo is unavailable.
    return tableStructureActions.includes(action) && (!action.startsWith('delete') ||
        editing.canReview && !sync.peerRefreshPending && !drafts.comment && !linkDialog.open);
}

export function updateAuthoringFields() {
    const { kind, target, action } = drafts.object;
    const layout = kind === 'layout';
    const choosing = layout && !action;
    authoring.palette.hidden = !choosing;
    authoring.back.hidden = !layout || !action;
    objects.title.textContent = layout ? tableActionLabel(action) ?? 'Table layout'
        : kind === 'insertTable' ? 'Insert table' : 'Insert picture';
    if (layout) {
        objects.dialog.setAttribute('aria-describedby', 'word-table-context');
    }
    const insert = kind === 'insertTable' || action === 'insertNested';
    authoring.grid.hidden = !insert && action !== 'merge';
    authoring.grid.toggleAttribute('data-table-picker', insert);
    const padding = action === 'cellPadding';
    authoring.sizeField.hidden = !padding && action !== 'rowHeight' && action !== 'columnWidth';
    authoring.colorField.hidden = action !== 'fill' && action !== 'border';
    const table = target?.table;
    const columns = table?.columns.length ?? 0;
    const rows = table?.rows.length ?? 0;
    authoring.help.textContent = '';
    if (action === 'deleteTable') authoring.help.textContent = 'Delete this table and all its contents?';
    if ((action === 'deleteRow' || action === 'deleteColumn') && !directTableAction(action))
        authoring.help.textContent = 'Undo is unavailable. Delete this ' + (action === 'deleteRow' ? 'row' : 'column') + ' and its contents?';
    if (insert || action === 'merge') {
        authoring.rows.max = insert ? '512' : rows - target.row;
        authoring.columns.max = insert ? '128' : columns - target.column;
        authoring.rows.value = insert ? 3 : Number(authoring.columns.max) === 1 ? 2 : 1;
        authoring.columns.value = insert ? 3 : Math.min(2, Number(authoring.columns.max));
        if (!insert) authoring.help.textContent = 'The selection starts at this cell and extends down and right.';
    }
    if (!authoring.sizeField.hidden) {
        const height = action === 'rowHeight';
        authoring.sizeLabel.textContent = padding ? 'Cell padding (pt)' : height ? 'Row height (pt)' : 'Column width (pt)';
        const twips = height ? table.rows[target.row].heightTwips : table.columns[target.column];
        authoring.size.min = padding ? '0' : '1';
        authoring.size.value = padding ? 7.2 : twips ? twips / 20 : height ? 24 : 72;
        if (padding) authoring.help.textContent = 'Sets the default padding for every cell in the table.';
    }
    if (!authoring.colorField.hidden) {
        const fill = action === 'fill';
        authoring.colorLabel.textContent = fill ? 'Fill color' : 'Border color';
        authoring.color.value = fill ? '#dbeafe' : '#334155';
    }
    authoring.rowSetting.parentElement.hidden = action !== 'rowHeader' && action !== 'rowCantSplit';
    authoring.tableAlign.parentElement.hidden = action !== 'tableAlign';
    authoring.cellVerticalAlign.parentElement.hidden = action !== 'cellVerticalAlign';
    authoring.margins.hidden = action !== 'cellMargins';
    if (!layout) return;

    const row = table.rows[target.row];
    // The projected cells and DOM omit occupied columns under vertical merges.
    const cell = row.cells[target.cell.cellIndex];
    if (!authoring.rowSetting.parentElement.hidden) {
        const header = action === 'rowHeader';
        authoring.rowLabel.textContent = header ? 'Repeat this row at the top of each page' : 'Prevent page breaks inside this row';
        authoring.rowSetting.checked = Boolean(header ? row.header : row.cantSplit);
        if (header && table.rows[target.row + 1]?.header)
            authoring.help.textContent = 'Turning this off also stops later rows from repeating.';
    }
    if (action === 'tableAlign') authoring.tableAlign.value = table.align ?? 'left';
    if (action === 'cellVerticalAlign') authoring.cellVerticalAlign.value = cell.verticalAlign ?? 'top';
    if (action === 'cellMargins') {
        authoring.help.textContent = 'Only changed sides of this cell will be saved.';
        for (const [side, input] of Object.entries(cellMargins)) {
            const twips = cell.padding?.[side];
            input.required = twips != null;
            input.value = twips == null ? '' : twips / 20;
        }
    }
    drafts.object.initialFields = new Map([...authoring.tableFields.querySelectorAll('input, select')]
        .filter(input => !input.closest('[hidden]'))
        .map(input => [input, tableFieldValue(input)]));
}

export function tableFieldValue(input) {
    if (input.type === 'number' && input.value !== '') return String(input.valueAsNumber);
    return input.type === 'checkbox' ? String(input.checked) : input.value;
}

export function tableFieldsChanged(pending) {
    for (const [input, initial] of pending.initialFields) {
        if (tableFieldValue(input) !== initial) return true;
    }
    return false;
}

export function tableActionLabel(action) {
    const button = tableActions.get(action);
    return button?.getAttribute('aria-label') ?? button?.textContent;
}

export function focusTableLayout(previousAction) {
    const focus = drafts.object.action
        ? [...drafts.object.initialFields.keys(), objects.apply].find(input => !input.disabled)
        : tableActions.get(previousAction) ?? authoring.palette.querySelector('button:enabled');
    (focus && !focus.disabled ? focus : objects.cancel).focus();
}
