import { cellAt, mayEditTableLayout, rangeForCells, tableEdit } from './cell-range.js';
import { byId, objects, tableEditCell, tableHeight, tableTools, tableToolsButton, tableWidth } from './dom.js';
import { updateFormatControls } from './formatting.js';
import { mayAuthor } from './guards.js';
import { colorHex } from './paragraphs.js';
import { canChangeTableLayout, canSizeTable } from './shapes.js';
import { drafts, model, saveState, selection } from './state.js';
import { updateDraftWarning } from './status.js';

export function createTables({ runEdit, tableResize }) {
    const tableLayoutTools = tableTools.querySelectorAll('[data-table-layout]');
    const tableCommands = tableTools.querySelectorAll('[data-table-command]');
    const tableInputs = tableTools.querySelectorAll('input');

    const separateTableButton = byId('separate-table-objects');

    function selectCell(row, column, extend = false) {
        const cell = cellAt(row, column);
        if (!cell) return;
        selection.cell = cell;
        if (!extend || !selection.anchor) selection.anchor = cell;
        updateTableControls();
        updateFormatControls(true);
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
        if (editable) {
            const { row, column, rows, columns } = range;
            byId('table-text-only').hidden = !textOnly;
            for (const control of tableLayoutTools) control.hidden = textOnly;
            const multiple = selection.cell.row !== selection.anchor.row || selection.cell.column !== selection.anchor.column;
            byId('table-position').textContent = multiple
                ? `Rows ${row + 1} to ${row + rows}, columns ${column + 1} to ${column + columns}`
                : `Row ${row + 1}, column ${column + 1}`;
            for (const td of cells) {
                const r = Number(td.dataset.row), c = Number(td.dataset.column);
                const included = r < row + rows && r + td.rowSpan > row && c < column + columns && c + td.colSpan > column;
                td.toggleAttribute('data-cell-selected', included);
            }
            if (!textOnly) {
                const { fill, border } = selection.cell;
                byId('table-fill').value = colorHex.test(fill) ? fill : '#ffffff';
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

    tableToolsButton.addEventListener('click', () => {
        if (tableToolsButton.disabled) return;
        const sidePanel = window.CellBridgeSidePanel;
        if (!sidePanel) {
            tableTools.hidden = !tableTools.hidden;
            tableToolsButton.setAttribute('aria-expanded', String(!tableTools.hidden));
            return;
        }
        if (sidePanel.isOpen('slides-table-tools')) {
            sidePanel.close({ restoreFocus: true });
            return;
        }
        if (sidePanel.open({
            id: 'slides-table-tools',
            title: 'Table properties',
            content: tableTools,
            onClose: () => {
                tableTools.hidden = true;
                tableToolsButton.setAttribute('aria-expanded', 'false');
            },
        })) {
            window.CellBridgeColors?.bind(tableTools);
            tableToolsButton.setAttribute('aria-expanded', 'true');
        }
    });

    for (const button of tableCommands) {
        button.addEventListener('click', () => { if (!button.disabled) tableAction(button.dataset.tableCommand); });
    }
    for (const [id, kind, property, coordinate] of [
        ['table-height', 'tableRowHeight', 'height', 'row'],
        ['table-width', 'tableColumnWidth', 'width', 'column'],
        ['table-fill', 'tableFill', 'color'],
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

    return { selectCell, updateTableControls, separateTableObjects, tableMenuItems, tableAction };
}
