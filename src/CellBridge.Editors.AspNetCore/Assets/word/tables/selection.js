import { tableLayouts } from '../../word-tables.js';
import { cellWritable, drafts, editing, objectEditsAvailable, writeBlocked } from '../access.js';
import { authoring, noteEdit, pageOptions, pageSetup, references } from '../controls.js';
import { model } from '../document/sources.js';
import { canInsertNote } from '../objects/note-model.js';
import { pageSetupAvailable } from '../objects/page-fields.js';
import { sameObjectLayout } from '../objects/target.js';
import { view } from '../session.js';
import { updateObjectCommands } from '../toolbar/context.js';

export let selectedTableCell;

export function authoringCell(element) {
    const cell = element.closest('td, th');
    return cell?.matches('[data-word-cell]') && cell.closest('table') === element.closest('table') &&
        !cell.closest('[inert]') ? cell : null;
}

export function canResizeCell(cell, column) {
    // A merged cell can span several columns or rows. Page splits also
    // add display-only height to rows.
    return column ? cell.colSpan === 1 : cell.rowSpan === 1 && !cell.closest('.word-split-row, .word-merged-row');
}

export function tableZoom(cell) {
    return cell.currentCSSZoom ?? (parseFloat(document.documentElement.style.getPropertyValue('--zoom')) || 1);
}

export function tableCellTarget(node, cell) {
    const { key, layout } = node.attrs;
    const { row, column, tableIndex } = cell.dataset;
    const table = Array.from(tableLayouts(layout?.table)).find(item => (item.tableIndex ?? 0) === Number(tableIndex));
    if (!table?.canEditStructure) return;
    return { cell, key, layout, table, row: Number(row), column: Number(column) };
}

export function selectTableCell(node, cell) {
    if (!editing.canEdit || writeBlocked() || selectedTableCell?.cell === cell) return;
    const target = tableCellTarget(node, cell);
    if (!target) return;
    clearTableCell();
    selectedTableCell = target;
    cell.classList.add('word-cell-selected');
    updateAuthoringToolbar();
}

export function clearTableCell() {
    selectedTableCell?.cell.classList.remove('word-cell-selected');
    selectedTableCell = null;
}

export function updateAuthoringToolbar() {
    const enabled = editing.canEdit && !writeBlocked() && !drafts.object;
    references.options.disabled = references.button.disabled = !enabled || !objectEditsAvailable();
    noteEdit.button.disabled = !enabled || !canInsertNote();
    pageSetup.button.disabled = !enabled || !pageSetupAvailable();
    for (const command of pageSetup.commands) {
        const field = command.dataset.pageField;
        command.disabled = pageSetup.button.disabled || field in pageOptions && model.revision.layout?.page?.[field] == null;
    }
    authoring.insertTable.disabled = authoring.insertPicture.disabled = !enabled;
    const hasCell = Boolean(selectedTableCell && view.dom.contains(selectedTableCell.cell) &&
        sameObjectLayout(selectedTableCell.layout, model.sourceByKey.get(selectedTableCell.key)));
    const editingCell = drafts.object?.kind === 'text' && drafts.object.cell === selectedTableCell?.cell;
    const canSwitch = editingCell && cellWritable(drafts.object);
    authoring.layout.disabled = !hasCell || !(enabled || canSwitch);
    authoring.cellLayout.hidden = !hasCell || !enabled;
    updateObjectCommands();
}

export function canAppendRow(pending) {
    const table = pending?.layout?.table;
    if (!table?.canEditStructure || pending.kind !== 'text' || pending.stale || !objectEditsAvailable() ||
        selectedTableCell?.cell !== pending.cell || selectedTableCell.table !== table ||
        selectedTableCell.row !== table.rows.length - 1 || selectedTableCell.column !== table.columns.length - 1 ||
        table.rows.length >= 512 || (table.rows.length + 1) * table.columns.length > 4000) return false;
    return table.rows.every(row => row.cells.length === table.columns.length && row.cells.every(cell =>
        cell.rowSpan === 1 && cell.colSpan === 1 && !cell.nestedTables?.length &&
        cell.paragraphs.length === 1 && cell.paragraphs[0].canEditText === true && !cell.paragraphs[0].picture));
}
