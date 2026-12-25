import { canAuthorStructure, canEditSelection, canManageSheet, linkShortcut, selectionTarget } from './actions.js';
import { openSelectedChartCommand } from './charts.js';
import { autoFitAction, clearContentsAction } from './context-menu.js';
import {
    addSheetButton, alignments, autoSumButton, chartLayer, copyCellsButton, currencyButton, decreaseDecimal,
    element, fillDown, fillRight, filterButton, findButton, fontMenus, formatToggles, freezeFirstColumn, freezeFirstRow,
    freezePanes, groupDigits, hyperlinkButton, increaseDecimal, namesButton, noFillButton, noteButton,
    numberFormat, pasteButtons, pasteTextButton, redoButton, removeAutoFilter, resetFontButtons, setAutoFilter,
    sheetMenuButton, sortAscending, sortDescending, structureShortcuts, toggleGridlines, undoButton, unfreezePanes
} from './elements.js';
import { openFilter } from './filter.js';
import { applyBorderPreset, openFormatInspector, openWorksheetHelp } from './format-tools.js';
import { bounds } from './geometry.js';
import { sheetActions } from './sheets.js';
import { cursor, model } from './state.js';
import { openStructure, startStructure } from './structure.js';

function clickIfEnabled(node) {
    if (node && !node.disabled) node.click();
}

function cmd(kind) {
    return structureShortcuts.find(button => button.dataset.structureCommand === kind);
}

function runCmd(kind) {
    const button = cmd(kind);
    if (!button || button.disabled) return;
    if (['updateChart', 'positionChart', 'deleteChart'].includes(kind)) {
        openSelectedChartCommand(kind);
    } else {
        startStructure(kind, selectionTarget());
    }
}

function setNumberPreset(value) {
    if (numberFormat.disabled) return;
    numberFormat.value = value;
    numberFormat.dispatchEvent(new Event('change', { bubbles: true }));
}

function setAlign(axis, value) {
    const select = alignments[axis];
    if (!select || select.disabled) return;
    select.value = value;
    select.dispatchEvent(new Event('change', { bubbles: true }));
}

function setZoom(value) {
    const zoom = element('zoom');
    if (!zoom || zoom.disabled) return;
    zoom.value = value;
    zoom.dispatchEvent(new Event('change', { bubbles: true }));
}

export function bindWorkbookMenubar() {
    const menubar = window.CellBridgeMenubar;
    if (!menubar) return;

    menubar.register([
        {
            id: 'file',
            label: 'File',
            items: () => {
                const save = element('save');
                const download = element('download-copy');
                const versions = element('version-history');
                const print = element('print');
                return [
                    {
                        id: 'menu-sheets-save',
                        label: 'Save',
                        shortcut: 'Control+s Meta+s',
                        disabled: !save || save.disabled,
                        run: () => clickIfEnabled(save),
                    },
                    null,
                    {
                        id: 'menu-sheets-download',
                        label: 'Download a copy (.xlsx)',
                        aliases: 'export save as xlsx',
                        disabled: !download || download.disabled || download.hasAttribute('aria-busy'),
                        run: () => clickIfEnabled(download),
                    },
                    {
                        id: 'menu-sheets-versions',
                        label: 'Version history',
                        aliases: 'revisions restore previous versions',
                        opensPanel: true,
                        disabled: !versions || versions.disabled,
                        run: () => clickIfEnabled(versions),
                    },
                    null,
                    {
                        id: 'menu-sheets-print',
                        label: 'Print…',
                        shortcut: 'Control+p Meta+p',
                        opensDialog: true,
                        disabled: !print || print.disabled,
                        run: () => clickIfEnabled(print),
                    },
                ];
            },
        },
        {
            id: 'edit',
            label: 'Edit',
            items: () => [
                {
                    id: 'menu-sheets-undo',
                    label: 'Undo',
                    shortcut: 'Control+z Meta+z',
                    disabled: undoButton.disabled,
                    run: () => clickIfEnabled(undoButton),
                },
                {
                    id: 'menu-sheets-redo',
                    label: 'Redo',
                    shortcut: 'Control+Shift+z Meta+Shift+z',
                    disabled: redoButton.disabled,
                    run: () => clickIfEnabled(redoButton),
                },
                null,
                {
                    id: 'menu-sheets-copy',
                    label: 'Copy',
                    shortcut: 'Control+c Meta+c',
                    disabled: copyCellsButton.disabled,
                    run: () => clickIfEnabled(copyCellsButton),
                },
                {
                    label: 'Paste / Paste special',
                    submenu: () => [
                        { id: 'menu-sheets-paste-all', label: 'Paste copied cells', shortcut: 'Control+v Meta+v',
                            disabled: pasteButtons.all.disabled, run: () => clickIfEnabled(pasteButtons.all) },
                        { id: 'menu-sheets-paste-values', label: 'Paste values only',
                            disabled: pasteButtons.values.disabled, run: () => clickIfEnabled(pasteButtons.values) },
                        { id: 'menu-sheets-paste-format', label: 'Paste formatting only',
                            disabled: pasteButtons.formatting.disabled, run: () => clickIfEnabled(pasteButtons.formatting) },
                        { id: 'menu-sheets-paste-transpose', label: 'Transpose',
                            disabled: pasteButtons.transpose.disabled, run: () => clickIfEnabled(pasteButtons.transpose) },
                        null,
                        { id: 'menu-sheets-paste-text', label: 'Paste text from clipboard',
                            disabled: pasteTextButton.disabled, run: () => clickIfEnabled(pasteTextButton) },
                    ],
                },
                null,
                {
                    id: 'menu-sheets-fill-down',
                    label: 'Fill down',
                    shortcut: 'Control+d',
                    disabled: fillDown.disabled,
                    run: () => clickIfEnabled(fillDown),
                },
                {
                    id: 'menu-sheets-fill-right',
                    label: 'Fill right',
                    shortcut: 'Control+r',
                    disabled: fillRight.disabled,
                    run: () => clickIfEnabled(fillRight),
                },
                null,
                {
                    id: 'menu-sheets-find',
                    label: 'Find and replace…',
                    shortcut: 'Control+f Meta+f',
                    disabled: findButton.disabled,
                    run: () => clickIfEnabled(findButton),
                },
                null,
                {
                    id: 'menu-sheets-delete-row',
                    label: 'Delete row',
                    destructive: true,
                    disabled: cmd('deleteRow')?.disabled ?? true,
                    run: () => runCmd('deleteRow'),
                },
                {
                    id: 'menu-sheets-delete-column',
                    label: 'Delete column',
                    destructive: true,
                    disabled: cmd('deleteColumn')?.disabled ?? true,
                    run: () => runCmd('deleteColumn'),
                },
                (() => {
                    const clear = clearContentsAction(selectionTarget());
                    return {
                        id: 'menu-sheets-clear-contents',
                        label: clear.label,
                        shortcut: 'Delete',
                        disabled: !canEditSelection() || Boolean(clear.disabled),
                        run: () => { if (canEditSelection() && !clear.disabled) clear.run(); },
                    };
                })(),
                null,
                {
                    label: 'Worksheet',
                    disabled: !model.sheet || !canManageSheet(model.sheet.name),
                    submenu: () => {
                        if (!model.sheet) return [];
                        return sheetActions(model.sheet.name, sheetMenuButton);
                    },
                },
            ],
        },
        {
            id: 'view',
            label: 'View',
            items: () => {
                const zoom = element('zoom');
                return [
                    {
                        label: 'Freeze panes',
                        submenu: () => [
                            { id: 'menu-sheets-freeze-panes', label: 'Freeze up to active cell',
                                disabled: freezePanes.disabled, run: () => clickIfEnabled(freezePanes) },
                            { id: 'menu-sheets-freeze-row', label: 'Freeze first row',
                                disabled: freezeFirstRow.disabled, run: () => clickIfEnabled(freezeFirstRow) },
                            { id: 'menu-sheets-freeze-col', label: 'Freeze first column',
                                disabled: freezeFirstColumn.disabled, run: () => clickIfEnabled(freezeFirstColumn) },
                            null,
                            { id: 'menu-sheets-unfreeze', label: 'Unfreeze panes',
                                disabled: unfreezePanes.disabled, run: () => clickIfEnabled(unfreezePanes) },
                        ],
                    },
                    {
                        id: 'menu-sheets-gridlines',
                        label: toggleGridlines.textContent || 'Toggle gridlines',
                        checked: toggleGridlines.textContent === 'Hide gridlines',
                        disabled: toggleGridlines.disabled,
                        run: () => clickIfEnabled(toggleGridlines),
                    },
                    null,
                    {
                        label: 'Zoom',
                        submenu: () => [...(zoom?.options ?? [])].map(option => ({
                            id: 'sheets-zoom-' + option.value,
                            label: option.label,
                            checked: zoom.value === option.value,
                            disabled: zoom.disabled,
                            run: () => setZoom(option.value),
                        })),
                    },
                ];
            },
        },
        {
            id: 'insert',
            label: 'Insert',
            items: () => {
                const chartSelected = Boolean(chartLayer.querySelector('.chart-selected'));
                const tableEdit = !(cmd('styleTable')?.disabled ?? true);
                return [
                    {
                        id: 'menu-sheets-insert-row',
                        label: 'Row',
                        aliases: 'insert row above',
                        disabled: cmd('insertRow')?.disabled ?? true,
                        run: () => runCmd('insertRow'),
                    },
                    {
                        id: 'menu-sheets-insert-column',
                        label: 'Column',
                        aliases: 'insert column left',
                        disabled: cmd('insertColumn')?.disabled ?? true,
                        run: () => runCmd('insertColumn'),
                    },
                    null,
                    {
                        id: 'menu-sheets-create-table',
                        label: 'Table…',
                        opensPanel: true,
                        disabled: cmd('createTable')?.disabled ?? true,
                        run: () => runCmd('createTable'),
                    },
                    ...(tableEdit ? [{
                        label: 'Table properties',
                        submenu: () => [
                            { id: 'menu-sheets-rename-table', label: 'Rename table…', opensPanel: true,
                                disabled: cmd('renameTable')?.disabled ?? true, run: () => runCmd('renameTable') },
                            { id: 'menu-sheets-resize-table', label: 'Resize table…', opensPanel: true,
                                disabled: cmd('resizeTable')?.disabled ?? true, run: () => runCmd('resizeTable') },
                            { id: 'menu-sheets-style-table', label: 'Table style…', opensPanel: true,
                                disabled: cmd('styleTable')?.disabled ?? true, run: () => runCmd('styleTable') },
                            { id: 'menu-sheets-banded-rows', label: cmd('toggleTableBandedRows')?.textContent || 'Toggle banded rows',
                                disabled: cmd('toggleTableBandedRows')?.disabled ?? true, run: () => runCmd('toggleTableBandedRows') },
                            { id: 'menu-sheets-table-totals', label: 'Toggle totals row',
                                disabled: cmd('toggleTableTotals')?.disabled ?? true, run: () => runCmd('toggleTableTotals') },
                            { id: 'menu-sheets-table-header', label: 'Rename table header',
                                disabled: cmd('renameTableHeader')?.disabled ?? true, run: () => runCmd('renameTableHeader') },
                            { id: 'menu-sheets-table-formula', label: 'Set calculated column formula…', opensPanel: true,
                                disabled: cmd('setTableColumnFormula')?.disabled ?? true, run: () => runCmd('setTableColumnFormula') },
                            { id: 'menu-sheets-clear-table-formula', label: 'Replace calculated column with values',
                                disabled: cmd('clearTableColumnFormula')?.disabled ?? true, run: () => runCmd('clearTableColumnFormula') },
                            null,
                            { id: 'menu-sheets-delete-table', label: 'Convert table to range', destructive: true,
                                disabled: cmd('deleteTable')?.disabled ?? true, run: () => runCmd('deleteTable') },
                        ],
                    }] : []),
                    {
                        id: 'menu-sheets-insert-chart',
                        label: chartSelected ? 'Edit selected chart…' : 'Chart…',
                        opensPanel: true,
                        disabled: chartSelected ? (cmd('updateChart')?.disabled ?? true) : (cmd('addChart')?.disabled ?? true),
                        run: () => runCmd(chartSelected ? 'updateChart' : 'addChart'),
                    },
                    ...(chartSelected ? [
                        { id: 'menu-sheets-position-chart', label: 'Position chart…', opensPanel: true,
                            disabled: cmd('positionChart')?.disabled ?? true, run: () => runCmd('positionChart') },
                        { id: 'menu-sheets-delete-chart', label: 'Delete chart', destructive: true,
                            disabled: cmd('deleteChart')?.disabled ?? true, run: () => runCmd('deleteChart') },
                    ] : []),
                    null,
                    {
                        id: 'menu-sheets-note',
                        label: noteButton.getAttribute('aria-label') || 'Note',
                        shortcut: 'Shift+F2',
                        opensDialog: true,
                        disabled: noteButton.disabled,
                        run: () => clickIfEnabled(noteButton),
                    },
                    {
                        id: 'menu-sheets-link',
                        label: hyperlinkButton.getAttribute('aria-label') || 'Link',
                        shortcut: linkShortcut().shortcut,
                        opensDialog: true,
                        disabled: hyperlinkButton.disabled,
                        run: () => clickIfEnabled(hyperlinkButton),
                    },
                    null,
                    {
                        id: 'menu-sheets-new-sheet',
                        label: 'New sheet',
                        disabled: addSheetButton.disabled,
                        run: () => clickIfEnabled(addSheetButton),
                    },
                ];
            },
        },
        {
            id: 'format',
            label: 'Format',
            items: () => [
                {
                    label: 'Number formats',
                    submenu: () => [
                        { id: 'menu-sheets-num-general', label: 'General', checked: numberFormat.value === 'general',
                            disabled: numberFormat.disabled, run: () => setNumberPreset('general') },
                        { id: 'menu-sheets-num-number', label: 'Number', checked: numberFormat.value === 'number',
                            disabled: numberFormat.disabled, run: () => setNumberPreset('number') },
                        { id: 'menu-sheets-num-percent', label: 'Percent', checked: numberFormat.value === 'percent',
                            disabled: numberFormat.disabled, run: () => setNumberPreset('percent') },
                        { id: 'menu-sheets-num-currency', label: 'Currency', checked: numberFormat.value === 'currency',
                            disabled: numberFormat.disabled, run: () => setNumberPreset('currency') },
                        { id: 'menu-sheets-num-currency-picker', label: 'Choose currency…',
                            disabled: currencyButton.disabled, run: () => clickIfEnabled(currencyButton) },
                        { id: 'menu-sheets-num-date', label: 'Date', checked: numberFormat.value === 'date',
                            disabled: numberFormat.disabled, run: () => setNumberPreset('date') },
                        null,
                        { id: 'menu-sheets-thousands', label: 'Thousands separator',
                            checked: groupDigits.getAttribute('aria-pressed') === 'true',
                            disabled: groupDigits.disabled, run: () => clickIfEnabled(groupDigits) },
                        { id: 'menu-sheets-inc-dec', label: 'Increase decimal places',
                            disabled: increaseDecimal.disabled, run: () => clickIfEnabled(increaseDecimal) },
                        { id: 'menu-sheets-dec-dec', label: 'Decrease decimal places',
                            disabled: decreaseDecimal.disabled, run: () => clickIfEnabled(decreaseDecimal) },
                        null,
                        { id: 'menu-sheets-custom-num', label: 'Custom number format…', opensPanel: true,
                            disabled: numberFormat.disabled, run: () => openFormatInspector(element('number-code')) },
                    ],
                },
                {
                    label: 'Text',
                    submenu: () => [
                        { id: 'menu-sheets-bold', label: 'Bold', shortcut: 'Control+b Meta+b',
                            checked: formatToggles.bold.getAttribute('aria-pressed') === 'true',
                            disabled: formatToggles.bold.disabled, run: () => clickIfEnabled(formatToggles.bold) },
                        { id: 'menu-sheets-italic', label: 'Italic', shortcut: 'Control+i Meta+i',
                            checked: formatToggles.italic.getAttribute('aria-pressed') === 'true',
                            disabled: formatToggles.italic.disabled, run: () => clickIfEnabled(formatToggles.italic) },
                        { id: 'menu-sheets-underline', label: 'Underline', shortcut: 'Control+u Meta+u',
                            checked: formatToggles.underline.getAttribute('aria-pressed') === 'true',
                            disabled: formatToggles.underline.disabled, run: () => clickIfEnabled(formatToggles.underline) },
                        { id: 'menu-sheets-strike', label: 'Strikethrough',
                            checked: formatToggles.strike.getAttribute('aria-pressed') === 'true',
                            disabled: formatToggles.strike.disabled, run: () => clickIfEnabled(formatToggles.strike) },
                        null,
                        { id: 'menu-sheets-font-family', label: 'Font family…',
                            disabled: fontMenus.fontName?.disabled ?? true,
                            run: () => clickIfEnabled(fontMenus.fontName) },
                        { id: 'menu-sheets-font-size', label: 'Font size…',
                            disabled: fontMenus.fontSize?.disabled ?? true,
                            run: () => clickIfEnabled(fontMenus.fontSize) },
                        { id: 'menu-sheets-text-color', label: 'Text color…',
                            disabled: element('font-color')?.disabled ?? true,
                            run: () => clickIfEnabled(element('font-color')) },
                        { id: 'menu-sheets-custom-text-color', label: 'Custom text color…',
                            opensPanel: true,
                            disabled: element('font-color')?.disabled ?? true,
                            run: () => { const input = element('font-color'); if (input && !input.disabled) window.CellBridgeColors?.openInSidePanel?.(input, 'Custom text color'); } },
                        { id: 'menu-sheets-fill-color', label: 'Fill color…',
                            disabled: element('fill-color')?.disabled ?? true,
                            run: () => clickIfEnabled(element('fill-color')) },
                        { id: 'menu-sheets-custom-fill-color', label: 'Custom fill color…',
                            opensPanel: true,
                            disabled: element('fill-color')?.disabled ?? true,
                            run: () => { const input = element('fill-color'); if (input && !input.disabled) window.CellBridgeColors?.openInSidePanel?.(input, 'Custom fill color'); } },
                        null,
                        { id: 'menu-sheets-reset-font', label: 'Reset font family',
                            disabled: resetFontButtons.fontName.disabled, run: () => clickIfEnabled(resetFontButtons.fontName) },
                        { id: 'menu-sheets-reset-size', label: 'Reset font size',
                            disabled: resetFontButtons.fontSize.disabled, run: () => clickIfEnabled(resetFontButtons.fontSize) },
                        { id: 'menu-sheets-no-fill', label: 'Clear cell fill',
                            disabled: noFillButton.disabled, run: () => clickIfEnabled(noFillButton) },
                    ],
                },
                {
                    label: 'Alignment, wrap & indent',
                    submenu: () => [
                        { type: 'heading', label: 'Horizontal' },
                        ...[['general', 'Auto'], ['left', 'Left'], ['center', 'Center'], ['right', 'Right'], ['justify', 'Justify']]
                            .map(([value, label]) => ({
                                id: 'menu-sheets-align-h-' + value, label,
                                checked: alignments.horizontal.value === value,
                                disabled: alignments.horizontal.disabled,
                                run: () => setAlign('horizontal', value),
                            })),
                        null,
                        { type: 'heading', label: 'Vertical' },
                        ...[['top', 'Top'], ['center', 'Middle'], ['bottom', 'Bottom']]
                            .map(([value, label]) => ({
                                id: 'menu-sheets-align-v-' + value, label,
                                checked: alignments.vertical.value === value,
                                disabled: alignments.vertical.disabled,
                                run: () => setAlign('vertical', value),
                            })),
                        null,
                        { id: 'menu-sheets-wrap', label: 'Wrap text',
                            checked: formatToggles.wrap.getAttribute('aria-pressed') === 'true',
                            disabled: formatToggles.wrap.disabled, run: () => clickIfEnabled(formatToggles.wrap) },
                        { id: 'menu-sheets-indent', label: 'Indent level…', opensPanel: true,
                            disabled: element('cell-indent')?.disabled ?? true,
                            run: () => openFormatInspector(element('cell-indent')) },
                    ],
                },
                {
                    label: 'Borders',
                    submenu: () => [
                        { id: 'menu-sheets-border-all', label: 'All borders', disabled: formatToggles.bold.disabled,
                            run: () => applyBorderPreset('all') },
                        { id: 'menu-sheets-border-outer', label: 'Outer borders', disabled: formatToggles.bold.disabled,
                            run: () => applyBorderPreset('outer') },
                        { id: 'menu-sheets-border-inner', label: 'Inner borders', disabled: formatToggles.bold.disabled,
                            run: () => applyBorderPreset('inner') },
                        { id: 'menu-sheets-border-top', label: 'Top border', disabled: formatToggles.bold.disabled,
                            run: () => applyBorderPreset('top') },
                        { id: 'menu-sheets-border-bottom', label: 'Bottom border', disabled: formatToggles.bold.disabled,
                            run: () => applyBorderPreset('bottom') },
                        { id: 'menu-sheets-border-left', label: 'Left border', disabled: formatToggles.bold.disabled,
                            run: () => applyBorderPreset('left') },
                        { id: 'menu-sheets-border-right', label: 'Right border', disabled: formatToggles.bold.disabled,
                            run: () => applyBorderPreset('right') },
                        { id: 'menu-sheets-border-horizontal', label: 'Inner horizontal borders', disabled: formatToggles.bold.disabled,
                            run: () => applyBorderPreset('horizontal') },
                        { id: 'menu-sheets-border-clear', label: 'Clear borders', disabled: formatToggles.bold.disabled,
                            run: () => applyBorderPreset('clear') },
                        null,
                        { id: 'menu-sheets-border-custom', label: 'Border edges & styles…', opensPanel: true,
                            disabled: element('border-edge')?.disabled ?? true,
                            run: () => openFormatInspector(element('border-edge')) },
                    ],
                },
                null,
                {
                    id: 'menu-sheets-merge',
                    label: 'Merge cells',
                    disabled: cmd('merge')?.disabled ?? true,
                    run: () => runCmd('merge'),
                },
                {
                    id: 'menu-sheets-unmerge',
                    label: 'Unmerge cells',
                    disabled: cmd('split')?.disabled ?? true,
                    run: () => runCmd('split'),
                },
                null,
                {
                    label: 'Conditional formatting',
                    submenu: () => [
                        { id: 'menu-sheets-add-rule', label: 'Add rule…', opensPanel: true,
                            disabled: cmd('addRule')?.disabled ?? true, run: () => runCmd('addRule') },
                        { id: 'menu-sheets-edit-rule', label: 'Manage rules…', opensPanel: true,
                            disabled: cmd('editRule')?.disabled ?? true, run: () => runCmd('editRule') },
                        { id: 'menu-sheets-clear-rules', label: 'Clear rules from selection', destructive: true,
                            disabled: cmd('clearRules')?.disabled ?? true, run: () => runCmd('clearRules') },
                    ],
                },
                {
                    id: 'menu-sheets-format-inspector',
                    label: 'Format & borders inspector…',
                    opensPanel: true,
                    disabled: formatToggles.bold.disabled,
                    run: () => openFormatInspector(),
                },
            ],
        },
        {
            id: 'data',
            label: 'Data',
            items: () => {
                const clearFilters = element('clear-auto-filter-criteria');
                return [
                    {
                        id: 'menu-sheets-sort-asc',
                        label: 'Sort A → Z (ascending)',
                        disabled: sortAscending.disabled,
                        run: () => clickIfEnabled(sortAscending),
                    },
                    {
                        id: 'menu-sheets-sort-desc',
                        label: 'Sort Z → A (descending)',
                        disabled: sortDescending.disabled,
                        run: () => clickIfEnabled(sortDescending),
                    },
                    null,
                    {
                        id: 'menu-sheets-filter-view',
                        label: 'Filter view…',
                        opensPanel: true,
                        disabled: filterButton.disabled,
                        run: () => openFilter(),
                    },
                    {
                        label: 'Saved filter arrows',
                        submenu: () => [
                            { id: 'menu-sheets-set-autofilter', label: setAutoFilter.textContent || 'Add filter arrows',
                                disabled: setAutoFilter.disabled, run: () => clickIfEnabled(setAutoFilter) },
                            { id: 'menu-sheets-clear-autofilter', label: 'Clear saved filters',
                                disabled: clearFilters.disabled || clearFilters.hidden, run: () => clickIfEnabled(clearFilters) },
                            { id: 'menu-sheets-remove-autofilter', label: removeAutoFilter.textContent || 'Remove filter arrows',
                                destructive: true, disabled: removeAutoFilter.disabled || removeAutoFilter.hidden,
                                run: () => clickIfEnabled(removeAutoFilter) },
                        ],
                    },
                    null,
                    {
                        id: 'menu-sheets-dropdown',
                        label: 'Dropdown list…',
                        opensPanel: true,
                        disabled: cmd('setDropdown')?.disabled ?? true,
                        run: () => runCmd('setDropdown'),
                    },
                    {
                        id: 'menu-sheets-validation',
                        label: 'Data validation…',
                        opensPanel: true,
                        disabled: cmd('setValidation')?.disabled ?? true,
                        run: () => runCmd('setValidation'),
                    },
                    {
                        id: 'menu-sheets-named-ranges',
                        label: 'Named ranges…',
                        opensPanel: true,
                        disabled: namesButton.disabled,
                        run: () => openStructure('defineName', selectionTarget(), { anchor: namesButton }),
                    },
                    null,
                    {
                        label: 'Rows & columns',
                        submenu: () => [
                            { id: 'menu-sheets-row-height', label: 'Row height…', opensPanel: true,
                                disabled: cmd('rowHeight')?.disabled ?? true, run: () => runCmd('rowHeight') },
                            { id: 'menu-sheets-autofit-row', label: 'AutoFit row height',
                                disabled: cmd('rowHeight')?.disabled ?? true,
                                run: () => { if (!cmd('rowHeight')?.disabled) autoFitAction('row', cursor.active.row).run(); } },
                            { id: 'menu-sheets-col-width', label: 'Column width…', opensPanel: true,
                                disabled: cmd('columnWidth')?.disabled ?? true, run: () => runCmd('columnWidth') },
                            { id: 'menu-sheets-autofit-col', label: 'AutoFit column width',
                                disabled: cmd('columnWidth')?.disabled ?? true,
                                run: () => { if (!cmd('columnWidth')?.disabled) autoFitAction('column', cursor.active.column).run(); } },
                            null,
                            { id: 'menu-sheets-hide-rows', label: 'Hide rows',
                                disabled: cmd('hideRows')?.disabled ?? true, run: () => runCmd('hideRows') },
                            { id: 'menu-sheets-show-rows', label: 'Unhide all rows',
                                disabled: cmd('showRows')?.disabled ?? true, run: () => runCmd('showRows') },
                            { id: 'menu-sheets-hide-cols', label: 'Hide columns',
                                disabled: cmd('hideColumns')?.disabled ?? true, run: () => runCmd('hideColumns') },
                            { id: 'menu-sheets-show-cols', label: 'Unhide all columns',
                                disabled: cmd('showColumns')?.disabled ?? true, run: () => runCmd('showColumns') },
                        ],
                    },
                    null,
                    {
                        id: 'menu-sheets-autosum',
                        label: 'AutoSum',
                        disabled: autoSumButton.disabled,
                        run: () => clickIfEnabled(autoSumButton),
                    },
                ];
            },
        },
        {
            id: 'help',
            label: 'Help',
            items: () => {
                const fx = element('formula-functions');
                return [
                    {
                        id: 'menu-sheets-help',
                        label: 'Keyboard shortcuts & help',
                        opensPanel: true,
                        run: () => openWorksheetHelp(),
                    },
                    {
                        id: 'menu-sheets-formula-help',
                        label: 'Formula help',
                        shortcut: 'Shift+F3',
                        disabled: !fx || fx.disabled,
                        run: () => clickIfEnabled(fx),
                    },
                ];
            },
        },
    ]);
}
