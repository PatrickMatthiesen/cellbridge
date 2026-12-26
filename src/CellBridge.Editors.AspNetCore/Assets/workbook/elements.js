export const element = id => document.getElementById(id);
export const grid = element('grid');

export const rows = element('rows');
export const tabs = element('sheets');
export const sheetPicker = element('sheet-picker');
export const addSheetButton = element('add-sheet');
export const sheetMenuButton = element('sheet-menu');
export const sheetNameForm = element('sheet-name-form');

export const sheetNameInput = element('sheet-name');
export const sheetNameApply = element('sheet-name-apply');
export const sheetNameCancel = element('sheet-name-cancel');
export const sheetNameMessage = element('sheet-name-message');

export const toolbar = document.querySelector('.editor-toolbar[data-editor="workbook"]');

export const structureShortcuts = [...toolbar.querySelectorAll('[data-structure-command]')];
export const tableTools = element('table-tools');
export const tableCreateButton = element('table-tools-button');
export const chartTools = element('chart-tools');

export const fillHandle = element('fill-handle');
export const fillPreview = element('fill-preview');
export const chartLayer = element('workbook-charts');
export const chartPositionPreview = element('chart-position-preview');
export const chartFields = element('chart-fields');

export const chartLegend = element('chart-legend');
// Register the category and up to six series before collecting the form's draft inputs.
export const chartCategories = chartDataRow('category');
export const chartSeries = Array.from({ length: 6 }, (_, index) => chartDataRow('series-' + index));
export const nameBox = element('address');
export const namesButton = element('named-ranges');
export const nameList = element('named-range-list');
export const rangeName = element('range-name');
export const rangeScope = element('range-scope');
export const rangeAddressInput = element('range-address');
export const dropdownOptions = element('dropdown-options');
export const removeDropdown = element('remove-dropdown');

export const validationOperator = element('validation-operator');

export const removeValidation = element('remove-validation');
export const extendButton = element('extend');
export const fillDown = element('fill-down');
export const fillRight = element('fill-right');
export const valueBar = element('value');
export const editor = element('cell-editor');
export const formulaReferences = element('formula-references');

export const functionButton = element('formula-functions');
export const functionPanel = element('function-panel');

export const cellChoices = element('cell-choices');
export const inputNavigation = element('input-navigation');
export const inputNavigationHelp = element('input-navigation-help');

export const previousInput = element('previous-input');
export const nextInput = element('next-input');
export const saveButton = element('save');

export const freezePanes = element('freeze-panes');
export const freezeFirstRow = element('freeze-first-row');
export const freezeFirstColumn = element('freeze-first-column');
export const unfreezePanes = element('unfreeze-panes');
export const toggleGridlines = element('toggle-gridlines');
export const toggleHeadings = element('toggle-headings');
export const toggleFormulaBar = element('toggle-formula-bar');
export const formulaBar = element('formula-bar');

export function showFormulaBar() {
    toggleFormulaBar.checked = true;
    formulaBar.hidden = false;
}

export const setAutoFilter = element('set-auto-filter');
export const removeAutoFilter = element('remove-auto-filter');
export const structureDialog = element('structure-dialog');
export const structureForm = element('structure-form');
export const structureCancel = element('structure-cancel');
export const structureApply = element('structure-apply');
export const inspector = element('worksheet-inspector');
export const inspectorClose = element('inspector-close');
export const inspectorApply = element('inspector-apply');
export const structureOpen = () => structureDialog.open || !inspector.hidden;

export const hyperlinkButton = element('hyperlink');

export const followSheetLink = element('follow-sheet-link');
export const mac = /Mac|iPhone|iPad/.test(navigator.platform);

export const hyperlinkKind = element('hyperlink-kind');
export const hyperlinkUrl = element('hyperlink-url');
export const hyperlinkSheet = element('hyperlink-sheet');
export const hyperlinkAddress = element('hyperlink-address');
export const openHyperlink = element('open-hyperlink');
export const openInternalLink = element('open-internal-link');
export const removeHyperlink = element('remove-hyperlink');
export const noteButton = element('cell-note');
export const noteText = element('note-text');
export const removeNote = element('remove-note');

export const sortDialog = element('sort-dialog');
export const sortForm = element('sort-form');

export const sortHeader = element('sort-header');
export const sortApply = element('sort-apply');

export const filterButton = element('filter-view');
export const filterDialog = element('filter-dialog');

export const filterClear = element('filter-clear');

export const undoButton = element('undo');
export const redoButton = element('redo');
export const formatToggles = {
    bold: element('bold'), italic: element('italic'), underline: element('underline'),
    wrap: element('wrap-text'), strike: element('strike')
};
export const alignments = { horizontal: element('align-horizontal'), vertical: element('align-vertical') };

export const alignmentButtons = [...element('alignment').querySelectorAll('[data-horizontal], [data-vertical]')];
export const percentStyle = element('percent-style');

export const fontInputs = { fontName: element('font-name'), fontSize: element('font-size') };
export const fontMenus = { fontName: element('font-name-button'), fontSize: element('font-size-button') };
export const resetFontButtons = { fontName: element('reset-font-name'), fontSize: element('reset-font-size') };
export const formatToolsButton = element('format-tools-button');
export const formatPanel = element('format-tools');
export const formatError = element('format-error');
export const numberCodeInput = element('number-code');
export const indentInput = element('cell-indent');
export const borderEdge = element('border-edge');
export const borderStyle = element('border-style');
export const borderColor = element('border-color');
export const applyBorder = element('apply-border');
export const copyCellsButton = element('copy-cells');
export const pasteToolsButton = element('paste-tools-button');
export const pasteTextButton = element('paste-text');
export const pasteButtons = {
    all: element('paste-cells'), values: element('paste-values'),
    formatting: element('paste-formatting'), transpose: element('paste-transpose')
};
export const noFillButton = element('no-fill');
export const numberFormat = element('number-format');
export const currencyButton = element('currency-button');
export const increaseDecimal = element('increase-decimal');
export const groupDigits = element('group-digits');
export const decreaseDecimal = element('decrease-decimal');
export const colorTools = [
    { property: 'color', id: 'font-color', label: 'font color' },
    { property: 'fill', id: 'fill-color', label: 'fill color' }
].map(tool => ({
    ...tool,
    wrapper: element(tool.id + '-tool'),
    input: element(tool.id),
    button: element('apply-' + tool.id)
}));
export const autoSumButton = element('auto-sum');
export const sortAscending = element('sort-ascending');
export const sortDescending = element('sort-descending');
export const findButton = element('find');
export const findBar = element('find-bar');
export const findText = element('find-text');
export const findPrevious = element('find-previous');
export const findNext = element('find-next');

export const replaceRow = element('replace-row');
export const toggleReplace = element('toggle-replace');

export const replaceButton = element('replace');
export const replaceAll = element('replace-all');
export const replaceResult = element('replace-result');

export const retry = element('retry');
export const fixFormula = element('fix-formula');
export const placeholder = element('placeholder');

export const tableCreateRange = element('structureTableRange');
export const tableCreateHeaders = element('structureTableHeaders');
export const tableCreateName = element('structureTableName');
export const tableRenameInput = element('structureRenameTableName');

function chartDataRow(key) {
    const row = element('chart-data-template').content.firstElementChild.cloneNode(true);
    const heading = row.querySelector('strong');
    const color = row.querySelector('input[type="color"]');
    const sheet = row.querySelector('select');
    const range = row.querySelector('input[type="text"]');
    heading.id = 'chart-' + key;
    row.setAttribute('aria-labelledby', heading.id);
    if (key === 'category') color.parentElement.remove();
    else {
        color.id = color.name = heading.id + '-color';
        window.CellBridgeColors?.bind?.(color);
    }
    sheet.id = sheet.name = heading.id + '-sheet';
    range.id = range.name = heading.id + '-range';
    chartFields.append(row);
    return { row, heading, color, sheet, range };
}
