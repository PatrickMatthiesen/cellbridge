import { cellAt, cellInRange, cellsInRange, mayEditTableLayout, rangeForCells, selectedCellElement, tableEdit } from './cell-range.js';
import { byId, objects, tableEditCell, tableHeight, tableTools, tableToolsButton, tableWidth } from './dom.js';
import { updateFormatControls } from './formatting.js';
import { mayAuthor } from './guards.js';
import { colorHex } from './paragraphs.js';
import { canChangeTableLayout, canSizeTable } from './shapes.js';
import { drafts, model, saveState, selection } from './state.js';
import { updateDraftWarning } from './status.js';

export function createTables({ objectClipboard, runEdit, tableResize }) {
    const tableLayoutTools = tableTools.querySelectorAll('[data-table-layout]');
    const tableCommands = tableTools.querySelectorAll('[data-table-command]');
    const tableInputs = tableTools.querySelectorAll('input:not(#table-fill)');
    const fills = document.querySelectorAll('#table-fill, input[data-command-ref="table-fill"]');
    const homeFill = byId('table-fill-home').closest('label');
    const shapeFill = byId('slidePaint-shapeFill');

    const separateTableButton = byId('separate-table-objects');

    function selectCell(row, column, extend = false) {
        const cell = cellAt(row, column);
        if (!cell) return;
        selection.cell = cell;
        if (!extend || !selection.anchor) selection.anchor = cell;
        updateSelectionControls();
    }

    function selectAllCells() {
        const table = selection.shape?.table;
        if (!table || !selection.cell) return;
        selection.anchor = cellAt(0, 0);
        selectCell(table.rows.length - 1, table.columns.length - 1, true);
    }

    function clearCellSelection() {
        selection.cell = selection.anchor = undefined;
        updateSelectionControls();
    }

    function updateSelectionControls() {
        updateTableControls();
        updateFormatControls(true);
        objectClipboard.updateClipboard();
    }

    function tableSizeValue(input) {
        const { table } = selection.shape;
        return input === tableHeight ? table.rows[selection.cell.row].height : table.columns[selection.cell.column];
    }

    function updateTableSizes(editable) {
        const draft = drafts.tableSize;
        if (draft && (!editable || draft.slide !== model.deck.slides[model.index] || draft.shape !== selection.shape ||
            draft.row !== selection.cell.row || draft.column !== selection.cell.column)) drafts.tableSize = undefined;
        if (editable) {
            for (const input of [tableHeight, tableWidth]) {
                if (drafts.tableSize?.input !== input) input.value = tableSizeValue(input);
            }
        }
        updateDraftWarning();
    }

    function updateTableControls() {
        const cells = objects.get(selection.shape)?.querySelectorAll('td[data-row]');
        const range = rangeForCells();
        const editable = Boolean(selection.shape?.table?.canEdit && range && !model.presenting);
        const enabled = editable && mayAuthor();
        const textOnly = editable && !canChangeTableLayout(selection.shape);
        // A structural save briefly clears the selection while restoring the edited table.
        const openDuringSave = saveState.authoring && tableToolsButton.getAttribute('aria-expanded') === 'true';
        tableToolsButton.disabled = !(enabled || openDuringSave);
        tableToolsButton.title = editable ? textOnly ? 'Table tools (edit and format cell text)' : 'Table tools' :
            'Select an editable table cell for Table tools.';
        tableEditCell.disabled = !enabled;
        separateTableButton.hidden = !editable || !selection.shape.table.canSeparateObjects;
        separateTableButton.disabled = !enabled || separateTableButton.hidden;
        const layoutEnabled = enabled && !textOnly;
        for (const input of tableInputs) input.disabled = !layoutEnabled;
        updateTableSizes(editable && !textOnly);
        for (const td of cells ?? []) {
            const r = Number(td.dataset.row), c = Number(td.dataset.column);
            td.toggleAttribute('data-cell-selected', Boolean(range && cellInRange(r, c, td.rowSpan, td.colSpan, range)));
        }
        shapeFill.hidden = Boolean(range);
        homeFill.hidden = !range;
        const selectedCells = range ? cellsInRange(selection.shape.table, range) : [];
        const fill = selectedCells[0]?.cell.fill;
        const filled = colorHex.test(fill) && selectedCells.every(({ cell }) => cell.fill === fill);
        const fillReadOnly = selectedCells.some(({ cell }) => cell.fillReadOnly);
        for (const input of fills) {
            input.disabled = !layoutEnabled || fillReadOnly;
            input.title = fillReadOnly ? 'The selection contains a cell with an unsupported fill.' : 'Fill selected cells';
            input.closest('label').toggleAttribute('data-mixed', !filled);
            const value = filled ? fill : '#ffffff';
            if (input.value !== value) input.value = value;
        }
        if (editable) {
            const { row, column, rows, columns } = range;
            byId('table-text-only').hidden = !textOnly;
            for (const control of tableLayoutTools) control.hidden = textOnly;
            const multiple = selectedCells.length > 1;
            byId('table-position').textContent = multiple
                ? `Rows ${row + 1} to ${row + rows}, columns ${column + 1} to ${column + columns}`
                : `Row ${row + 1}, column ${column + 1}`;
            if (!textOnly) {
                const { border } = selection.cell;
                byId('table-border').value = colorHex.test(border) ? border : '#cbd5e1';
            }
        }
        const reasons = layoutEnabled ? tableCommandReasons() : {};
        for (const button of tableCommands) {
            const reason = reasons[button.dataset.tableCommand];
            button.disabled = !layoutEnabled || Boolean(reason);
            button.title = reason || '';
        }
    }

    function separateTableObjects() {
        if (!mayAuthor() || !selection.shape?.table?.textOnly || !selection.shape.table.canSeparateObjects ||
            !selection.shape.table.canEdit || !selection.cell) return;
        void runEdit(tableEdit('separateTableObjects', { slideId: model.deck.slides[model.index].slideId }));
    }

    function tableCommandReasons() {
        const { rows, columns } = selection.shape.table;
        const canAddRow = rows.length < 100 && (rows.length + 1) * columns.length <= 2500;
        const canAddColumn = columns.length < 100 && rows.length * (columns.length + 1) <= 2500;
        const selectedCells = objects.get(selection.shape).querySelectorAll('td[data-cell-selected]');
        const canSplit = selection.cell.rowSpan > 1 || selection.cell.colSpan > 1;
        const rowLimit = canAddRow ? '' : 'Tables can have up to 100 rows and 2,500 cells.';
        const columnLimit = canAddColumn ? '' : 'Tables can have up to 100 columns and 2,500 cells.';
        const fit = canSizeTable(selection.shape) ? '' : 'AutoFit needs an unmerged, untransformed table outside a group.';
        return {
            fitRow: fit, fitColumn: fit,
            rowBefore: rowLimit, rowAfter: rowLimit, columnBefore: columnLimit, columnAfter: columnLimit,
            tableDeleteRow: rows.length > 1 ? '' : 'A table needs at least one row.',
            tableDeleteColumn: columns.length > 1 ? '' : 'A table needs at least one column.',
            tableMerge: selectedCells.length <= 1 ? 'Select at least two cells.' :
                [...selectedCells].some(cell => cell.rowSpan > 1 || cell.colSpan > 1) ? 'Split merged cells in the range first.' : '',
            tableSplit: canSplit ? '' : 'Select a merged cell to split.',
        };
    }

    function tableMenuItems(run) {
        const reasons = tableCommandReasons();
        return [...tableCommands].map(button => {
            const kind = button.dataset.tableCommand;
            return {
                label: button.textContent, disabled: Boolean(reasons[kind]),
                title: reasons[kind] || '', destructive: kind.startsWith('tableDelete'),
                run: () => run(kind),
            };
        });
    }

    function tableAction(kind) {
        if (!mayEditTableLayout() || tableCommandReasons()[kind]) return;
        const { row, column, rowSpan, colSpan } = selection.cell;
        if (kind === 'fitRow') return tableResize.fitTableAxis(selection.shape, 'row', row);
        if (kind === 'fitColumn') return tableResize.fitTableAxis(selection.shape, 'column', column);
        const edits = {
            rowBefore: ['tableInsertRow', { row }], rowAfter: ['tableInsertRow', { row: row + rowSpan }],
            columnBefore: ['tableInsertColumn', { column }], columnAfter: ['tableInsertColumn', { column: column + colSpan }],
            tableDeleteRow: [kind, { row }], tableDeleteColumn: [kind, { column }],
            tableMerge: [kind, rangeForCells()], tableSplit: [kind, { row, column }],
        };
        if (Object.hasOwn(edits, kind)) void runEdit(tableEdit(...edits[kind]));
    }

    separateTableButton.addEventListener('click', separateTableObjects);

    for (const input of fills) {
        input.addEventListener('change', () => {
            if (input.disabled || !mayEditTableLayout()) return;
            const range = rangeForCells();
            if (cellsInRange(selection.shape.table, range).some(({ cell }) => cell.fillReadOnly)) return;
            // Return keyboard ribbon users to the range before the revision replaces its cells.
            if (!tableTools.contains(input) && input === document.activeElement) selectedCellElement()?.focus({ preventScroll: true });
            void runEdit(tableEdit('tableFill', { ...range, color: input.value.toUpperCase() }));
        });
    }
    for (const button of tableCommands) {
        button.addEventListener('click', () => { if (!button.disabled) tableAction(button.dataset.tableCommand); });
    }
    for (const [id, kind, property, coordinate] of [
        ['table-height', 'tableRowHeight', 'height', 'row'],
        ['table-width', 'tableColumnWidth', 'width', 'column'],
        ['table-border', 'tableBorder', 'color'],
    ]) {
        const input = byId(id);
        input.addEventListener('change', () => {
            if (input.disabled || !mayEditTableLayout() || !input.reportValidity()) return;
            if (coordinate) {
                if (drafts.tableSize?.input === input) drafts.tableSize = undefined;
                updateDraftWarning();
                if (input.valueAsNumber === tableSizeValue(input)) return;
            }
            const { row, column } = selection.cell;
            void runEdit(tableEdit(kind, coordinate ? {
                [coordinate]: coordinate === 'row' ? row : column, [property]: input.valueAsNumber,
            } : { row, column, color: input.value.toUpperCase() }));
        });
        if (!coordinate) continue;
        input.addEventListener('input', () => {
            if (input.disabled || !mayEditTableLayout()) return;
            const { row, column } = selection.cell;
            drafts.tableSize = input.valueAsNumber === tableSizeValue(input) ? undefined :
                { input, slide: model.deck.slides[model.index], shape: selection.shape, row, column };
            updateDraftWarning();
        });
        function discardSize() {
            if (drafts.tableSize?.input !== input) return;
            drafts.tableSize = undefined;
            updateTableControls();
        }
        input.addEventListener('blur', () => { if (mayAuthor()) discardSize(); });
        input.addEventListener('keydown', event => {
            if (event.key !== 'Escape' || drafts.tableSize?.input !== input) return;
            event.preventDefault();
            discardSize();
        });
    }

    return { selectCell, selectAllCells, clearCellSelection, updateTableControls, separateTableObjects, tableMenuItems, tableAction };
}
