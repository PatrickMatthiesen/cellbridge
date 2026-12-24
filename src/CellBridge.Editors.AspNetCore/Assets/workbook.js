'use strict';

(() => {
    const rowCount = 10000;
    const columnCount = 128;
    const changeLimit = 1000;
    const sortScanLimit = 4 * changeLimit;
    const sortMergeScanLimit = 16 * sortScanLimit;
    const requestLimit = 256 * 1024;
    const requestLimitMessage = 'Each save supports up to 1,000 cell changes and 256 KiB. Reduce the size of this edit.';
    const requestEncoder = new TextEncoder();
    const requestEnvelopeSizes = new WeakMap();
    const cellChangeSizes = new WeakMap();
    const preSaveEntries = new WeakMap();
    const cellLengthLimit = 32767;
    const previewDelay = 200;
    const workbookClipboardType = 'application/x-cellbridge-workbook-range';
    const element = id => document.getElementById(id);
    const grid = element('grid');
    const sheet = element('sheet');
    const headers = element('column-headers');
    const rows = element('rows');
    const tabs = element('sheets');
    const sheetPicker = element('sheet-picker');
    const addSheetButton = element('add-sheet');
    const sheetMenuButton = element('sheet-menu');
    const sheetNameForm = element('sheet-name-form');
    const sheetNameLabel = element('sheet-name-label');
    const sheetNameInput = element('sheet-name');
    const sheetNameApply = element('sheet-name-apply');
    const sheetNameCancel = element('sheet-name-cancel');
    const sheetNameMessage = element('sheet-name-message');
    const sheetCommands = new Set(['addSheet', 'renameSheet', 'deleteSheet', 'moveSheet', 'duplicateSheet']);
    const toolbar = document.querySelector('.editor-toolbar[data-editor="workbook"]');
    const worksheetHelp = element('worksheet-help');
    const structureShortcuts = [...toolbar.querySelectorAll('[data-structure-command]')];
    const tableTools = element('table-tools');
    const chartTools = element('chart-tools');
    const tableToolsButton = element('table-tools-button');
    const chartToolsButton = element('chart-tools-button');
    const workbookToolHelp = element('workbook-tool-help');
    const selection = element('selection');
    const fillHandle = element('fill-handle');
    const fillPreview = element('fill-preview');
    const chartLayer = element('workbook-charts');
    const chartPositionPreview = element('chart-position-preview');
    const chartFields = element('chart-fields');
    const chartTitle = element('chart-title');
    const chartLegend = element('chart-legend');
    // Register the category and up to six series before collecting the form's draft inputs.
    const chartCategories = chartDataRow('category');
    const chartSeries = Array.from({ length: 6 }, (_, index) => chartDataRow('series-' + index));
    const nameBox = element('address');
    const namesButton = element('named-ranges');
    const viewNamesButton = element('view-named-ranges');
    const nameList = element('named-range-list');
    const rangeName = element('range-name');
    const rangeScope = element('range-scope');
    const rangeAddressInput = element('range-address');
    const dropdownOptions = element('dropdown-options');
    const removeDropdown = element('remove-dropdown');
    const validationType = element('validation-type');
    const validationOperator = element('validation-operator');
    const validationFirst = element('validation-formula1');
    const validationSecond = element('validation-formula2');
    const validationSource = element('validation-source');
    const validationChoices = element('validation-choices');
    const validationAllowBlank = element('validation-allow-blank');
    const removeValidation = element('remove-validation');
    const extendButton = element('extend');
    const extendViewButton = element('extend-view');
    const fillDown = element('fill-down');
    const fillRight = element('fill-right');
    const valueBar = element('value');
    const editor = element('cell-editor');
    const formulaReferences = element('formula-references');
    const referenceBoxes = new WeakMap();
    const functionButton = element('formula-functions');
    const functionPanel = element('function-panel');
    const formulaHelp = window.CellBridgeWorkbookFormulas?.create({
        popup: element('formula-help'),
        button: functionButton,
        panel: functionPanel,
        functionTarget,
        insertFunction,
        displayDate,
        referenceLayer: formulaReferences,
        referenceBounds({ top, left, bottom, right }) {
            if (top >= rowCount || left >= columnCount) return;
            return {
                top: topOf(top), left: leftOf(left),
                width: leftOf(Math.min(right + 1, columnCount)) - leftOf(left),
                height: topOf(Math.min(bottom + 1, rowCount)) - topOf(top)
            };
        },
        clipEditor(input) {
            if (input !== editor) return;
            const rect = grid.getBoundingClientRect();
            return {
                top: rect.top + grid.clientTop + (active.row < frozenRows ? headingHeight : topOf(frozenRows)),
                left: rect.left + grid.clientLeft + (active.column < frozenColumns ? headerWidth : leftOf(frozenColumns)),
                right: rect.left + grid.clientLeft + grid.clientWidth,
                bottom: rect.top + grid.clientTop + grid.clientHeight
            };
        }
    });
    const cellChoices = element('cell-choices');
    const inputNavigation = element('input-navigation');
    const inputNavigationHelp = element('input-navigation-help');
    const formulaResultStatus = element('formula-result-status');
    const sheetCalculationStatus = element('sheet-calculation-status');
    const previousInput = element('previous-input');
    const nextInput = element('next-input');
    const saveButton = element('save');
    const structureButton = element('structure');
    const viewToolsButton = element('view-tools-button');
    const freezePanes = element('freeze-panes');
    const freezeFirstRow = element('freeze-first-row');
    const freezeFirstColumn = element('freeze-first-column');
    const unfreezePanes = element('unfreeze-panes');
    const toggleGridlines = element('toggle-gridlines');
    const setAutoFilter = element('set-auto-filter');
    const removeAutoFilter = element('remove-auto-filter');
    const structureDialog = element('structure-dialog');
    const structureForm = element('structure-form');
    const structureHelp = element('structure-help');
    const structureCancel = element('structure-cancel');
    const structureApply = element('structure-apply');
    const structureMessage = element('structure-message');
    const hyperlinkButton = element('hyperlink');
    const hyperlinkLabel = hyperlinkButton.querySelector('span');
    const followWebLink = element('follow-web-link');
    const followSheetLink = element('follow-sheet-link');
    const mac = /Mac|iPhone|iPad/.test(navigator.platform);
    const defaultLinkShortcut = {
        label: mac ? '⌘+K' : 'Ctrl+K', aria: 'Control+k Meta+k', shortcut: mac ? 'Meta+K' : 'Control+K'
    };
    const linkShortcut = () => window.CellBridgeCommands?.linkShortcut ?? defaultLinkShortcut;
    const internalLinkKeys = link => link.editable ? 'Enter ' + linkShortcut().aria : 'Enter';
    const hyperlinkKind = element('hyperlink-kind');
    const hyperlinkUrl = element('hyperlink-url');
    const hyperlinkSheet = element('hyperlink-sheet');
    const hyperlinkAddress = element('hyperlink-address');
    const openHyperlink = element('open-hyperlink');
    const openInternalLink = element('open-internal-link');
    const removeHyperlink = element('remove-hyperlink');
    const noteButton = element('cell-note');
    const noteText = element('note-text');
    const removeNote = element('remove-note');
    const structureFields = [...structureForm.querySelectorAll('[data-commands]')];
    const structureInputs = [...structureForm.querySelectorAll('[data-commands] :is(input, select, textarea)[name]')];
    const structureDefaults = new Map();
    const sortDialog = element('sort-dialog');
    const sortForm = element('sort-form');
    const sortScope = element('sort-scope');
    const sortHeader = element('sort-header');
    const sortApply = element('sort-apply');
    const sortMessage = element('sort-message');
    const filterButton = element('filter-view');
    const filterDialog = element('filter-dialog');
    const filterColumn = element('filter-column');
    const filterHeader = element('filter-header');
    const filterSearch = element('filter-search');
    const filterAll = element('filter-all');
    const filterValues = element('filter-values');
    const filterClear = element('filter-clear');
    let filterView, filterDraft;
    const undoButton = element('undo');
    const redoButton = element('redo');
    const formatToggles = {
        bold: element('bold'), italic: element('italic'), underline: element('underline'),
        wrap: element('wrap-text'), strike: element('strike')
    };
    const alignments = { horizontal: element('align-horizontal'), vertical: element('align-vertical') };
    const alignmentValues = {
        horizontal: ['general', 'left', 'center', 'right', 'justify'],
        vertical: ['top', 'center', 'bottom']
    };
    const fontInputs = { fontName: element('font-name'), fontSize: element('font-size') };
    const fontMenus = { fontName: element('font-name-button'), fontSize: element('font-size-button') };
    const resetFontButtons = { fontName: element('reset-font-name'), fontSize: element('reset-font-size') };
    const formatToolsButton = element('format-tools-button');
    const formatPanel = element('format-tools');
    const formatError = element('format-error');
    const numberCodeInput = element('number-code');
    const indentInput = element('cell-indent');
    const borderEdge = element('border-edge');
    const borderStyle = element('border-style');
    const borderColor = element('border-color');
    const applyBorder = element('apply-border');
    const copyCellsButton = element('copy-cells');
    const pasteToolsButton = element('paste-tools-button');
    const pasteTextButton = element('paste-text');
    const pasteButtons = { all: element('paste-cells'), values: element('paste-values'), formatting: element('paste-formatting') };
    const noFillButton = element('no-fill');
    const numberFormat = element('number-format');
    const currencyButton = element('currency-button');
    const increaseDecimal = element('increase-decimal');
    const groupDigits = element('group-digits');
    const decreaseDecimal = element('decrease-decimal');
    const colorTools = [
        { property: 'color', id: 'font-color', label: 'font color', fallback: '#000000' },
        { property: 'fill', id: 'fill-color', label: 'fill color', fallback: '#FFFF00' }
    ].map(tool => ({
        ...tool,
        wrapper: element(tool.id + '-tool'),
        input: element(tool.id),
        button: element('apply-' + tool.id)
    }));
    const autoSumButton = element('auto-sum');
    const sortAscending = element('sort-ascending');
    const sortDescending = element('sort-descending');
    const findButton = element('find');
    const findBar = element('find-bar');
    const findText = element('find-text');
    const findPrevious = element('find-previous');
    const findNext = element('find-next');
    const findResult = element('find-result');
    const replaceRow = element('replace-row');
    const toggleReplace = element('toggle-replace');
    const replaceText = element('replace-text');
    const replaceButton = element('replace');
    const replaceAll = element('replace-all');
    const replaceResult = element('replace-result');
    const status = element('save-status');
    const retry = element('retry');
    const fixFormula = element('fix-formula');
    const placeholder = element('placeholder');
    // WebKit can omit inherited properties while the grid is hidden at startup.
    const style = getComputedStyle(document.documentElement);
    const baseRow = parseFloat(style.getPropertyValue('--row-height'));
    const baseColumn = parseFloat(style.getPropertyValue('--column-width'));
    const baseFont = parseFloat(style.getPropertyValue('--cell-font'));
    const gridFontFamily = style.fontFamily || 'sans-serif';
    const cellTextContext = typeof CanvasRenderingContext2D === 'function'
        ? document.createElement('canvas').getContext('2d') : null;
    let headingHeight = baseRow;
    let rowOffsets;
    let columnOffsets;
    let hasHiddenRows, hasHiddenColumns;
    let frozenRows = 0;
    let frozenColumns = 0;
    let rowsAt100;
    let columnsAt100;
    let zoom = 100;
    const headerWidth = parseFloat(style.getPropertyValue('--row-header'));
    const { documentId, apiUrl } = document.body.dataset;
    let client;

    let workbook;
    let currentSheet;
    let inputColumns;
    let active = { row: 0, column: 0 };
    let end = active;
    let edit;
    let referenceDrag;
    let referenceClick = false;
    let openingReferencePicker = false;
    let displayedChoices;
    let renderedWindow;
    const renderedRows = new Map();
    let paintedRange;
    let paintedActive;
    let frame;
    let dragging = false;
    let fillDrag;
    let fillClickPointer;
    let pressedLink;
    let extending = false;
    let matches = new Map();
    let matchIndexes = [];
    const renderedFormats = new WeakMap();
    const renderedDisplays = new WeakMap();
    const conditionalStats = new Map();
    let leaveGrid = false;
    let submittedChanges;
    let submittedDimensions;
    let submittedSorts;
    let submittedValidationChanges;
    let sortTarget;
    let selectedChart;
    const chartTargets = new WeakMap();
    const chartSignatures = new WeakMap();
    let renderedCharts;
    let chartDrag;
    let peerRefreshPending = false;
    let axisResize;
    let worksheetContextAnchor;
    let sheetNameTarget;
    let contextHeaderButtons = [];
    let structureTarget;
    let applyingStructure = false;
    let postingStructure = false;
    let structureStale = false;
    let lastSaveAutomatic = false;
    let saveError = '';
    let recoverySheets;
    let uncertainCells;
    let recoveryCommand;
    let conflictRequiresReload = false;
    let notice = '';
    let loadFailed = false;
    let pending = new Map();
    let dimensions = new Map();
    const pendingSorts = new Set();
    let pendingCalculation;
    let copiedRange;
    let pasteTextTarget;
    const undo = [];
    const redo = [];
    const session = window.CellBridgeSession({
        dirty, save, recovery: recoveryReport,
        downloadVersion: () => workbook?.version,
    });
    document.addEventListener('editorsaveavailabilitychange', () => {
        updateControls();
        updateNotice();
    });
    const numberPattern = /^[+-]?(?:(?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
    const storedNumberPattern = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
    const textOrder = new Intl.Collator(undefined, { sensitivity: 'base' });
    const borderProperties = ['borderTop', 'borderRight', 'borderBottom', 'borderLeft'];
    const borderStrokes = {
        thin: '1px solid', medium: '2px solid', thick: '3px solid', hair: '1px solid', double: '3px double',
        dotted: '1px dotted', dashed: '1px dashed', dashDot: '1px dashed', dashDotDot: '1px dashed',
        mediumDashed: '2px dashed', mediumDashDot: '2px dashed', mediumDashDotDot: '2px dashed', slantDashDot: '2px dashed'
    };
    const noBorder = { style: 'none' };
    const unsupportedBorder = { style: 'unsupported' };
    const unsupportedSelectionEdges = new Set();
    const defaultFormat = {
        bold: false, italic: false, color: '#000000', fill: 'none', numberFormat: 'general',
        indent: 0, borderTop: noBorder, borderRight: noBorder, borderBottom: noBorder, borderLeft: noBorder,
        underline: false, strike: false, wrap: false, horizontal: 'general', vertical: 'bottom', fontName: '', fontSize: 0
    };
    const mixedFormat = Symbol('mixed');
    const tableStyles = new Map([
        ['TableStyleMedium2', { header: '#156082', stripe: '#C0E6F5' }],
        ['TableStyleMedium4', { header: '#196B24', stripe: '#C1F0C8' }],
        ['TableStyleMedium9', { header: '#156082', stripe: '#83CCEB', body: '#C0E6F5' }],
        ['TableStyleLight1', { header: '#FFFFFF', stripe: '#D9D9D9', text: '#000000' }]
    ]);
    const formatProperties = Object.keys(defaultFormat);
    const formatReferences = {
        fill: ['fillId', 'fillFingerprint'],
        numberFormat: ['numberFormatId', 'numberCode', 'decimals', 'currency', 'grouped']
    };
    const hexColor = /^#[0-9a-f]{6}$/i;
    const serifFonts = /^(?:cambria|georgia|times new roman|garamond|book antiqua|palatino linotype)$/i;
    const monospaceFonts = /^(?:consolas|courier new|lucida console)$/i;
    const fingerprintPattern = /^[0-9a-f]{64}$/;
    const currencyNames = {
        USD: 'US dollar', EUR: 'Euro', GBP: 'British pound', DKK: 'Danish krone',
        SEK: 'Swedish krona', NOK: 'Norwegian krone', JPY: 'Japanese yen', CAD: 'Canadian dollar',
        AUD: 'Australian dollar', CHF: 'Swiss franc', INR: 'Indian rupee', CNY: 'Chinese yuan'
    };
    const currencySymbols = { USD: '$', EUR: '€', GBP: '£', INR: '₹' };
    const decimalPresets = new Set(['number', 'percent', 'currency']);
    const numberFormats = new Map();
    const customNumberFormats = new Map();
    const fontFamilies = new Map();
    const dateEpoch = Date.UTC(1899, 11, 31);
    const dateEpoch1904 = Date.UTC(1904, 0, 1);
    const shortMonths = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const millisecondsPerDay = 86400000;
    const customFormatHelp = 'Use Excel to change this unsupported number format.';
    const customCodeHelp = 'Edit the custom number code in Format or choose a preset.';

    const columnName = column => column < 26
        ? String.fromCharCode(65 + column)
        : String.fromCharCode(64 + Math.floor(column / 26), 65 + column % 26);
    const columnNames = Array.from({ length: columnCount }, (_, column) => columnName(column));
    const columnIndexes = new Map(columnNames.map((name, column) => [name, column]));
    const gridRange = 'A1:' + columnNames.at(-1) + rowCount;
    const address = ({ row, column }) => columnNames[column] + (row + 1);
    function parseAddress(text) {
        const parts = /^\$?([A-Z]{1,2})\$?([1-9]\d{0,4})$/.exec(text.trim().toUpperCase());
        if (!parts) return null;
        const row = Number(parts[2]) - 1;
        const column = columnIndexes.get(parts[1]);
        return column !== undefined && row < rowCount ? { row, column } : null;
    }
    const leftOf = column => columnOffsets[column];
    const topOf = row => rowOffsets[row];
    const widthOf = column => leftOf(column + 1) - leftOf(column);
    const heightOf = row => topOf(row + 1) - topOf(row);
    const clamp = (number, count) => Math.min(count - 1, Math.max(0, number));
    const cellId = cellAddress => 'cell-' + cellAddress;
    const positionIndex = ({ row, column }) => row * columnCount + column;
    const mergeAt = (position, worksheet = currentSheet) => worksheet?.merges.find(({ anchor, bottom, right }) =>
        position.row >= anchor.row && position.row <= bottom &&
        position.column >= anchor.column && position.column <= right);
    const anchorAt = position => mergeAt(position)?.anchor ?? position;
    const positionVisible = ({ row, column }) => heightOf(row) > 0 && widthOf(column) > 0;
    const selectionEndVisible = () => end.rangeOrigin ? positionVisible(end) : cellVisible(end);
    const hasVisibleSelection = () => Boolean(currentSheet && cellVisible(active) && selectionEndVisible() &&
        (!end.rangeOrigin || positionVisible(end.rangeOrigin)));
    function bounds() {
        const start = end.rangeOrigin ?? active;
        return {
            top: Math.min(start.row, end.row),
            bottom: Math.max(start.row, end.row),
            left: Math.min(start.column, end.column),
            right: Math.max(start.column, end.column)
        };
    }

    function cellVisible(position, merge = mergeAt(position)) {
        const { row, column } = position;
        if (merge && (row !== merge.anchor.row || column !== merge.anchor.column)) return false;
        return topOf((merge?.bottom ?? row) + 1) > topOf(row) &&
            leftOf((merge?.right ?? column) + 1) > leftOf(column);
    }

    function nearestVisiblePosition({ row, column }) {
        const nearest = (offsets, index) => offsets[index + 1] > offsets[index] ? index
            : axisStep(offsets, index, 1) ?? axisStep(offsets, index, -1);
        const visibleRow = nearest(rowOffsets, row);
        const visibleColumn = nearest(columnOffsets, column);
        if (visibleRow === null || visibleColumn === null) return null;
        return { row: visibleRow, column: visibleColumn };
    }

    function reconcileSelection() {
        if (end.rangeOrigin) {
            // A covered destination has no rendered cell. Saving must not move Delete to its anchor.
            if (positionVisible(active) && positionVisible(end.rangeOrigin) && positionVisible(end)) return;
            end = active;
        }
        active = anchorAt(active);
        end = anchorAt(end);
        if (hasVisibleSelection()) return;
        const position = nearestVisiblePosition(active);
        active = end = position ? anchorAt(position) : active;
    }

    function offsets(count, start, dimensions, fallback, toPixels, percent = zoom) {
        const values = [start];
        for (let index = 0; index < count; index++) {
            const size = dimensions?.[index + 1];
            const pixels = Number.isFinite(size) && size >= 0 ? toPixels(size) : fallback;
            values.push(values[index] + Math.round(pixels * percent / 100));
        }
        return values;
    }

    function indexAt(values, coordinate) {
        let low = 0;
        let high = values.length - 1;
        while (low < high) {
            const middle = Math.ceil((low + high) / 2);
            if (values[middle] <= coordinate) low = middle;
            else high = middle - 1;
        }
        return clamp(low, values.length - 1);
    }

    // Keep a scrollable strip even when a saved freeze is larger than this viewport.
    // The full counts stay on the worksheet and are reapplied after resize or zoom.
    function frozenCount(count, offsets, viewport, reserve) {
        if (!Number.isInteger(count) || count <= 0 || count >= offsets.length - 1) return 0;
        const limit = viewport - Math.min(reserve, (viewport - offsets[0]) / 2);
        return Math.min(count, indexAt(offsets, limit));
    }

    function sizePanes(force = false) {
        const layout = currentSheet?.layout;
        const row = frozenCount(layout?.frozenRows, rowOffsets, grid.clientHeight, headingHeight);
        const column = frozenCount(layout?.frozenColumns, columnOffsets, grid.clientWidth, baseColumn * zoom / 100);
        if (!force && row === frozenRows && column === frozenColumns) return false;
        frozenRows = row;
        frozenColumns = column;
        sheet.classList.toggle('has-panes', Boolean(row || column));
        columnHeaders.forEach((header, index) => {
            header.classList.toggle('frozen-column', index < column);
            header.style.left = index < column ? leftOf(index) + 'px' : '';
        });
        return true;
    }

    function sizeSheet() {
        cancelAxisResize();
        const layout = currentSheet?.layout;
        const defaultWidth = layout ? columnPixels(layout.defaultColumnWidth ?? 64 / 7) : baseColumn;
        const defaultHeight = layout ? rowPixels(layout.defaultRowHeight ?? 15) : baseRow;
        const heights = displayedSizes('row');
        const widths = displayedSizes('column');
        rowOffsets = offsets(rowCount, headingHeight, heights, defaultHeight, rowPixels);
        columnOffsets = offsets(columnCount, headerWidth, widths, defaultWidth, columnPixels);
        rowsAt100 = zoom === 100 ? rowOffsets : offsets(rowCount, baseRow, heights, defaultHeight, rowPixels, 100);
        columnsAt100 = zoom === 100 ? columnOffsets
            : offsets(columnCount, headerWidth, widths, defaultWidth, columnPixels, 100);
        hasHiddenRows = rowsAt100.some((value, i) => i > 0 && value === rowsAt100[i - 1]);
        hasHiddenColumns = columnsAt100.some((value, i) => i > 0 && value === columnsAt100[i - 1]);
        // Keep native dimensions for sizing and unhide commands, even at 100% zoom.
        if (filterView) {
            let removed = 0;
            rowOffsets = rowOffsets.map((offset, index) => {
                if (filterView.hidden.has(index - 1)) removed += offset - rowOffsets[index - 1];
                return offset - removed;
            });
        }
        updateInputNavigation();
        sheet.style.width = leftOf(columnCount) + 'px';
        sheet.style.height = topOf(rowCount) + 'px';
        sheet.classList.toggle('no-grid-lines', layout?.showGridLines === false);
        sizePanes(true);
        renderCharts();
        columnHeaders.forEach((header, column) => {
            header.hidden = widthOf(column) === 0;
            header.style.flexBasis = widthOf(column) + 'px';
        });
    }

    // Column widths use the Normal font's maximum digit width, seven pixels for Calibri 11.
    const columnDigitWidth = 7;
    const columnPixels = width => Math.floor(width * columnDigitWidth);
    const rowPixels = points => points * 4 / 3;
    const maximumAxisSize = { row: 409, column: 255 };

    function renderCharts() {
        const preview = pendingCalculation?.sheets?.get(currentSheet?.name);
        const saved = currentSheet?.charts;
        const charts = preview ? preview.charts : saved;
        const stale = Boolean(pendingCalculation && !preview);
        const editable = Boolean(workbook?.canWrite && !readOnlySheet(currentSheet));
        const sheetName = currentSheet?.name;
        const sameLayer = renderedCharts && renderedCharts.sheetName === sheetName && renderedCharts.rowOffsets === rowOffsets &&
            renderedCharts.columnOffsets === columnOffsets && renderedCharts.editable === editable;
        if (sameLayer && renderedCharts.charts === charts && renderedCharts.saved === saved && renderedCharts.stale === stale) return;
        const previous = renderedCharts?.entries ?? [];
        const entries = (charts ?? []).map((chart, index) => {
            const target = editable && savedChartTarget(chart, charts, saved);
            // Chart objects are immutable within a response. Compare content only across snapshots.
            if (!chartSignatures.has(chart)) chartSignatures.set(chart, JSON.stringify(chart));
            const key = chartSignatures.get(chart);
            const targetKey = target && (target.id ?? target.title);
            const existing = previous[index];
            if (sameLayer && existing?.key === key && existing.targetKey === targetKey) {
                if (renderedCharts.stale !== stale && existing.node)
                    window.CellBridgeWorkbookCharts.updateStatus(existing.node.querySelector('.chart-graphic'), chart, stale);
                return existing;
            }
            const actions = editable ? node => addChartActions(node, chart, index, target) : undefined;
            const node = window.CellBridgeWorkbookCharts.render([chart], columnOffsets, rowOffsets, zoom,
                { stale, actions }).firstElementChild;
            return { key, targetKey, node };
        });
        renderedCharts = { sheetName, rowOffsets, columnOffsets, editable, entries, charts, saved, stale };
        if (previous.length === entries.length && previous.every((entry, index) => entry === entries[index])) return;

        cancelChartDrag();
        const focused = document.activeElement;
        const focusedChart = chartLayer.contains(focused) ? focused.closest('.workbook-chart')?.dataset.chartKey : undefined;
        for (const [index, entry] of previous.entries()) {
            if (entry === entries[index] || !entry.node) continue;
            if (worksheetContextAnchor && entry.node.contains(worksheetContextAnchor)) closeWorksheetContextMenu();
            entry.node.remove();
        }
        let next = null;
        for (let index = entries.length - 1; index >= 0; index--) {
            const node = entries[index].node;
            if (!node) continue;
            if (node.parentNode !== chartLayer) chartLayer.insertBefore(node, next);
            next = node;
        }
        if (selectedChart && !chartLayer.querySelector('.chart-selected')) selectedChart = undefined;
        updateWorksheetActions();
        if (focusedChart && !focused.isConnected) {
            const chart = [...chartLayer.children].find(node => node.dataset.chartKey === focusedChart);
            const control = chart?.getElementsByClassName(focused.className)[0];
            (control && !control.disabled && !control.hidden ? control : chart?.querySelector('.chart-select') ?? grid)
                .focus({ preventScroll: true });
        }
    }

    const sameChartAnchors = (chart, other) => ['start', 'end'].every(edge => chart[edge] && other[edge] &&
        ['row', 'column', 'x', 'y'].every(field => chart[edge][field] === other[edge][field]));

    function savedChartTarget(chart, charts, saved) {
        if (!saved) return;
        let matchesChart;
        if (chart.id != null) {
            if (typeof chart.id !== 'string' || !chart.id) return;
            matchesChart = candidate => candidate.id === chart.id;
        } else {
            // Only older projections rely on unique titles. Never fall back from a missing ID in a mixed drawing.
            const title = chart.title?.trim();
            if (!title || title.length > 120 || saved.some(candidate => candidate.id != null)) return;
            matchesChart = candidate => candidate.title?.trim().toUpperCase() === title.toUpperCase();
        }
        const matches = saved.filter(matchesChart);
        if (matches.length === 1 && (charts === saved || charts.filter(matchesChart).length === 1) &&
            sameChartAnchors(matches[0], chart)) return matches[0];
    }

    function chartIdentity(target) {
        return target.chart.id ? { chart: { id: target.chart.id } } : { name: target.title };
    }

    function addChartActions(node, chart, index, saved) {
        const title = chart.title?.trim() || String(index + 1);
        const key = JSON.stringify([currentSheet.name, index, chart.id, chart.id ? null : title, chart.start, chart.end]);
        node.dataset.chartKey = key;
        node.style.pointerEvents = 'auto';
        const select = document.createElement('button');
        select.type = 'button';
        select.className = 'chart-select';
        select.textContent = '⋯';
        select.title = 'Select chart ' + title;
        select.setAttribute('aria-label', select.title);
        const remove = document.createElement('button');
        remove.type = 'button';
        remove.className = 'chart-delete';
        remove.textContent = '×';
        remove.title = 'Delete chart';
        remove.setAttribute('aria-label', remove.title);
        if (!saved) {
            remove.title = 'This chart cannot be deleted here.';
            remove.setAttribute('aria-description', remove.title);
        }
        remove.addEventListener('click', () => {
            if (node.isConnected && selectedChart === key) openSelectedChartCommand('deleteChart');
        });
        select.addEventListener('click', event => {
            if (event.detail <= 1) selectChart(selectedChart === key ? undefined : key);
        });
        node.addEventListener('mousedown', event => {
            // Keep the draft focused until the plot click can commit it and select the chart.
            if (event.button === 0 && !event.target.closest('button')) event.preventDefault();
        });
        node.addEventListener('click', event => {
            if (event.target.closest('button') || !finishEdit()) return;
            // Committing a draft can redraw the chart layer.
            const control = node.isConnected ? select : [...chartLayer.children]
                .find(chart => chart.dataset.chartKey === key)?.querySelector('.chart-select');
            if (!control) return;
            if (selectedChart !== key) selectChart(key);
            control.focus({ preventScroll: true });
        });
        node.addEventListener('keydown', event => {
            if (isContextMenuKey(event)) {
                openChartContextMenu(node, event.target.closest('button') ?? select, event);
                return;
            }
            if (saved?.id && event.key === 'F2' && !event.altKey && !event.ctrlKey && !event.metaKey &&
                !event.shiftKey && canOpenInteractiveWorksheetAction()) {
                event.preventDefault();
                selectChart(key);
                openSelectedChartCommand('updateChart');
                return;
            }
            if (selectedChart !== key) return;
            if (event.key === 'Delete' && !remove.disabled) {
                event.preventDefault();
                remove.click();
            } else if (event.key === 'Escape') {
                event.preventDefault();
                selectChart();
                select.focus({ preventScroll: true });
            }
        });
        node.append(select, remove);
        if (saved) {
            const target = { key, sheet: currentSheet.name, chart: saved, title: saved.title?.trim() || 'Chart ' + title };
            chartTargets.set(node, target);
            node.addEventListener('contextmenu', event => {
                openChartContextMenu(node, event.target.closest('button') ?? select, event);
            });
            select.setAttribute('aria-keyshortcuts', saved.id ? 'F2 Shift+F10 ContextMenu' : 'Shift+F10 ContextMenu');
            if (saved.id) {
                const button = document.createElement('button');
                button.type = 'button';
                button.className = 'chart-edit';
                button.textContent = '✎';
                button.title = 'Edit chart (F2)';
                button.setAttribute('aria-label', 'Edit chart');
                button.setAttribute('aria-haspopup', 'dialog');
                button.setAttribute('aria-controls', 'structure-dialog');
                button.addEventListener('click', () => {
                    if (node.isConnected) openSelectedChartCommand('updateChart', target);
                });
                node.append(button);
            }
            const range = occupiedChartRange(chart);
            for (const [action, label, symbol] of [['move', 'Move', '✥'], ['resize', 'Resize', '↘']]) {
                const handle = document.createElement('button');
                handle.type = 'button';
                handle.className = 'chart-' + action;
                handle.textContent = symbol;
                handle.title = label + ' chart ' + title;
                handle.setAttribute('aria-label', handle.title);
                handle.setAttribute('aria-haspopup', 'dialog');
                handle.addEventListener('pointerdown', event => startChartDrag(event, target, range, action));
                handle.addEventListener('click', event => {
                    if (event.detail === 0 && canOpenInteractiveWorksheetAction() && chartTargetMatches(target)) {
                        openStructure('positionChart', range, { chartTarget: target, anchor: handle });
                    }
                });
                node.append(handle);
            }
        }
        paintChartSelection(node, key === selectedChart);
    }

    function paintChartSelection(node, selected) {
        node.classList.toggle('chart-selected', selected);
        const select = node.querySelector('.chart-select');
        if (select.getAttribute('aria-pressed') !== String(selected)) select.setAttribute('aria-pressed', selected);
        const remove = node.querySelector('.chart-delete');
        const target = chartTargets.get(node);
        const cannotDelete = !target || !chartTargetMatches(target) || !canOpenWorksheetAction();
        if (remove.hidden === selected) remove.hidden = !selected;
        if (remove.disabled !== cannotDelete) remove.disabled = cannotDelete;
        const cannotEdit = !canOpenInteractiveWorksheetAction();
        for (const handle of node.querySelectorAll('.chart-edit, .chart-move, .chart-resize')) {
            if (handle.hidden === selected) handle.hidden = !selected;
            if (handle.disabled !== cannotEdit) handle.disabled = cannotEdit;
        }
    }

    function selectChart(key) {
        if (key !== selectedChart) {
            pasteTextTarget = undefined;
            closeWorksheetContextMenu();
        }
        cancelChartDrag();
        selectedChart = key;
        refreshPanelTarget();
        updateClipboardControls();
        for (const node of chartLayer.children) {
            if (node.dataset.chartKey) paintChartSelection(node, node.dataset.chartKey === key);
        }
        updateWorksheetActions();
    }

    function openSelectedChartCommand(kind, target = chartTargets.get(chartLayer.querySelector('.chart-selected')), anchor) {
        if (!target || !chartTargetMatches(target)) return;
        if (kind === 'deleteChart') {
            if (!canOpenWorksheetAction() || !finishEdit() || !chartTargetMatches(target)) return;
            void runStructure({ kind, sheet: target.sheet, range: rangeLabel(bounds()), ...chartIdentity(target) },
                { chartTarget: target });
        } else if (canOpenInteractiveWorksheetAction()) {
            openStructure(kind, occupiedChartRange(target.chart), { chartTarget: target, anchor });
        }
    }

    function canOpenInteractiveWorksheetAction() {
        return canAuthorStructure() && canInteractWithWorksheet();
    }

    function canInteractWithWorksheet() {
        return worksheetActionAvailable() && !peerRefreshPending && !edit && !dragging && !fillDrag && !axisResize;
    }

    function chartTargetMatches(target) {
        if (selectedChart !== target.key || currentSheet?.name !== target.sheet || peerRefreshPending) return false;
        return Boolean(savedChartTarget(target.chart, currentSheet.charts, currentSheet.charts));
    }

    function occupiedChartRange({ start, end }) {
        return {
            first: { row: start.row, column: start.column },
            last: { row: Math.min(rowCount - 1, end.row - Number(end.y === 0)),
                column: Math.min(columnCount - 1, end.column - Number(end.x === 0)) }
        };
    }

    function chartPositionBox({ first, last }) {
        if (first.row < 0 || first.column < 0 || last.row >= rowCount || last.column >= columnCount ||
            last.row - first.row < 2 || last.column - first.column < 1 || !positionVisible(first)) return;
        const left = leftOf(first.column);
        const top = topOf(first.row);
        const width = leftOf(last.column + 1) - left;
        const height = topOf(last.row + 1) - top;
        const scale = zoom / 100;
        if (columnsAt100[last.column + 1] - columnsAt100[first.column] < 132 ||
            rowsAt100[last.row + 1] - rowsAt100[first.row] < 100 || width / scale < 132 || height / scale < 100) return;
        return { left, top, width, height };
    }

    function startChartDrag(event, target, range, action) {
        if (event.button !== 0 || !event.isPrimary || chartDrag ||
            !canOpenInteractiveWorksheetAction() || !chartTargetMatches(target)) return;
        event.preventDefault();
        event.currentTarget.focus({ preventScroll: true });
        try {
            grid.setPointerCapture(event.pointerId);
        } catch {
            return;
        }
        const { first, last } = range;
        chartDrag = {
            pointerId: event.pointerId, target, range, action,
            x: event.clientX, y: event.clientY,
            originX: event.clientX + grid.scrollLeft, originY: event.clientY + grid.scrollTop,
            left: action === 'move' ? leftOf(first.column) : leftOf(last.column + 1),
            top: action === 'move' ? topOf(first.row) : topOf(last.row + 1)
        };
    }

    function nearestChartLine(offsets, coordinate) {
        const i = indexAt(offsets, coordinate);
        return coordinate - offsets[i] > offsets[i + 1] - coordinate ? i + 1 : i;
    }

    function chartDragProposal() {
        const { x, y, originX, originY, left, top, range, action } = chartDrag;
        const dx = x + grid.scrollLeft - originX;
        const dy = y + grid.scrollTop - originY;
        if (Math.max(Math.abs(dx), Math.abs(dy)) < 3) return;
        const column = nearestChartLine(columnOffsets, left + dx);
        const row = nearestChartLine(rowOffsets, top + dy);
        let { first, last } = range;
        if (action === 'move') {
            const rows = last.row - first.row;
            const columns = last.column - first.column;
            first = { row: clamp(row, rowCount - rows), column: clamp(column, columnCount - columns) };
            last = { row: first.row + rows, column: first.column + columns };
        } else {
            last = { row: row - 1, column: column - 1 };
        }
        const box = chartPositionBox({ first, last });
        if (!box || rangeAddress(first, last) === rangeAddress(range.first, range.last)) return;
        return { first, last, box };
    }

    function paintChartDrag() {
        const proposal = chartDragProposal();
        chartPositionPreview.hidden = !proposal;
        if (!proposal) return;
        for (const [dimension, value] of Object.entries(proposal.box)) chartPositionPreview.style[dimension] = value + 'px';
        chartPositionPreview.textContent = rangeAddress(proposal.first, proposal.last);
    }

    function cancelChartDrag() {
        if (!chartDrag) return;
        const { pointerId } = chartDrag;
        chartDrag = undefined;
        chartPositionPreview.hidden = true;
        if (grid.hasPointerCapture(pointerId)) grid.releasePointerCapture(pointerId);
    }

    function trackChartPointer(event) {
        if (event.pointerId !== chartDrag?.pointerId) return false;
        if (!canOpenInteractiveWorksheetAction() || !chartTargetMatches(chartDrag.target)) {
            cancelChartDrag();
            return false;
        }
        chartDrag.x = event.clientX;
        chartDrag.y = event.clientY;
        return true;
    }

    grid.addEventListener('pointermove', event => {
        if (!trackChartPointer(event)) return;
        if (event.buttons & 1) paintChartDrag();
        else cancelChartDrag();
    });
    grid.addEventListener('pointerup', event => {
        if (event.button !== 0 || !trackChartPointer(event)) return;
        const { target } = chartDrag;
        const proposal = chartDragProposal();
        cancelChartDrag();
        if (proposal && chartTargetMatches(target)) {
            void runStructure({
                kind: 'positionChart', sheet: currentSheet.name,
                range: rangeAddress(proposal.first, proposal.last), ...chartIdentity(target)
            }, { chartTarget: target });
        }
    });
    for (const type of ['pointercancel', 'lostpointercapture']) {
        grid.addEventListener(type, event => {
            if (event.target === grid && event.pointerId === chartDrag?.pointerId) cancelChartDrag();
        });
    }
    grid.addEventListener('scroll', () => {
        if (chartDrag) paintChartDrag();
    }, { passive: true });
    document.addEventListener('focusout', cancelChartDrag);
    window.addEventListener('blur', cancelChartDrag);
    document.addEventListener('keydown', event => {
        if (!chartDrag || event.key !== 'Escape') return;
        event.preventDefault();
        event.stopPropagation();
        cancelChartDrag();
    }, { capture: true });

    function setZoom(percent) {
        if (!finishEdit()) return;
        closeWorksheetContextMenu();
        cancelFillDrag();
        zoom = percent;
        headingHeight = Math.round(baseRow * zoom / 100);
        grid.style.setProperty('--row-height', headingHeight + 'px');
        grid.style.setProperty('--cell-font', baseFont * zoom / 100 + 'px');
        element('zoom').textContent = zoom + '%';
        element('zoom-in').disabled = zoom >= 200;
        element('zoom-out').disabled = zoom <= 70;
        sizeSheet();
        if (currentSheet) {
            reconcileSelection();
            indexMatches();
            renderSelection(true);
            reveal(active, true);
            updateValueBar();
        }
    }

    element('zoom-in').addEventListener('click', () => setZoom(zoom + 10));
    element('zoom-out').addEventListener('click', () => setZoom(zoom - 10));
    element('zoom').addEventListener('click', () => setZoom(100));

    function gridItem(className, role, text = '') {
        const item = document.createElement('div');
        item.className = className;
        item.setAttribute('role', role);
        item.textContent = text;
        return item;
    }

    function axisHeader(axis, index) {
        const isRow = axis === 'row';
        const label = isRow ? String(index + 1) : columnName(index);
        const header = gridItem(axis + '-header', axis + 'header');
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'axis-actions';
        button.tabIndex = -1;
        button.textContent = label;
        button.title = (isRow ? 'Row ' : 'Column ') + label + ' actions';
        button.setAttribute('aria-label', button.title);
        button.setAttribute('aria-haspopup', 'menu');
        button.setAttribute('aria-expanded', 'false');
        button.addEventListener('click', event => {
            if (worksheetContextAnchor === button) closeWorksheetContextMenu();
            else openAxisContextMenu(axis, index, button, event);
        });
        const divider = document.createElement('span');
        divider.className = 'axis-divider';
        divider.title = 'Drag to resize or double-click to fit ' + axis + ' to contents';
        divider.dataset.axis = axis;
        divider.dataset.index = index;
        divider.setAttribute('aria-hidden', 'true');
        divider.addEventListener('pointerdown', event => startAxisResize(event, axis, index));
        divider.addEventListener('contextmenu', event => event.stopPropagation());
        header.append(button, divider);
        header.addEventListener('contextmenu', event => {
            openAxisContextMenu(axis, index, button, event);
        });
        button.addEventListener('keydown', event => {
            if (isContextMenuKey(event)) openAxisContextMenu(axis, index, button, event);
        });
        button.setAttribute('aria-keyshortcuts', 'Shift+F10 ContextMenu');
        return header;
    }

    const resizePreview = document.createElement('div');
    resizePreview.className = 'axis-resize-preview';
    resizePreview.setAttribute('aria-hidden', 'true');
    resizePreview.hidden = true;
    const resizeLabel = document.createElement('span');
    resizePreview.append(resizeLabel);
    grid.append(resizePreview);

    function canResizeAxis() {
        return workbook?.canWrite && !readOnlySheet(currentSheet) && !applyingStructure && !worksheetDialogOpen() &&
            !dragging && !fillDrag && !peerRefreshPending && (!edit || edit.sheet === currentSheet.name);
    }

    function savedSizes(worksheet, axis) {
        return axis === 'row' ? worksheet?.layout?.rowHeights : worksheet?.layout?.columnWidths;
    }

    function displayedSizes(axis) {
        const original = savedSizes(currentSheet, axis);
        if (!dimensions.size) return original;
        const sizes = { ...original };
        for (const change of dimensions.values()) {
            if (change.sheet !== currentSheet?.name || change.axis !== axis) continue;
            if (change.size == null) delete sizes[change.index];
            else sizes[change.index] = change.size;
        }
        return sizes;
    }

    // Resizing does not need to end an edit or flush a half-written formula.
    // Keep the native size (including an inherited default) for local Undo.
    function changeDimensions(changes, undoing = false) {
        const next = new Map(dimensions);
        for (const { axis, index, size, previous } of changes) {
            const sheet = currentSheet.name;
            const key = JSON.stringify([sheet, axis, index]);
            const target = undoing ? previous : size;
            if (target === (savedSizes(currentSheet, axis)?.[index] ?? null)) next.delete(key);
            else next.set(key, { sheet, axis, index, size: target });
        }
        if (!fitsSaveRequest(pending, workbook, undefined, next) ||
            (submittedChanges && !fitsSaveRequest(changesAfterSave(pending), workbook, submittedChanges,
                dimensionsAfterSave(next)))) {
            setNotice('Resize fewer rows or columns, or save your pending changes first.');
            return false;
        }
        dimensions = next;
        if (!dimensions.size && !pending.size && !conflictRequiresReload) saveError = '';
        sizeSheet();
        renderSelection(true);
        // The visible range can stay the same even though every cell after
        // the divider moved. Refresh its geometry before fitting the labels.
        renderGrid(true);
        if (edit?.input === editor) placeBox(editor, activeBox());
        updateValueBar();
        formulaHelp?.resize();
        if (frozenRows || frozenColumns) positionReferences();
        return true;
    }

    function recordDimensions(axis, first, last, size) {
        const sizes = displayedSizes(axis);
        const resized = [];
        for (let index = first + 1; index <= last + 1; index++) {
            const previous = sizes?.[index] ?? null;
            if (previous !== size && previous !== 0) resized.push({ axis, index, previous, size });
        }
        if (!resized.length) return true;
        if (!changeDimensions(resized)) return false;
        undo.push({ sheet: currentSheet.name, changes: [], resized });
        redo.length = 0;
        updateNotice();
        updateControls();
        session.changed();
        return true;
    }

    function axisScroll(axis, index) {
        if (axis === 'row') return index < frozenRows ? 0 : grid.scrollTop;
        return index < frozenColumns ? 0 : grid.scrollLeft;
    }

    function startAxisResize(event, axis, index) {
        if (event.button !== 0 || !event.isPrimary || axisResize || !canResizeAxis()) return;
        const isRow = axis === 'row';
        const pixels = isRow ? heightOf(index) : widthOf(index);
        if (pixels <= 0) return;
        event.preventDefault();
        // The grid survives when scrolling replaces the header that started the drag.
        try {
            grid.setPointerCapture(event.pointerId);
        } catch {
            return;
        }
        const position = { row: active.row, column: active.column, [axis]: index };
        const coordinate = isRow ? event.clientY : event.clientX;
        axisResize = {
            axis, index, position, pointerId: event.pointerId, pixels, origin: coordinate, coordinate,
            scroll: axisScroll(axis, index)
        };
        grid.dataset.axisResize = axis;
    }

    function axisSize(axis, unscaled) {
        // Round column widths up to keep the pixel when columnPixels rounds down.
        const requested = axis === 'row' ? Math.round(unscaled * 3 / 4 * 100) / 100
            : Math.ceil(Math.round(unscaled) * 100 / columnDigitWidth) / 100;
        return Math.min(maximumAxisSize[axis], Math.max(0, requested));
    }

    function axisResizeProposal() {
        const { axis, index, origin, coordinate, scroll, pixels } = axisResize;
        if (Math.abs(coordinate - origin) < 3) return;
        const isRow = axis === 'row';
        const scale = zoom / 100;
        const scrollOffset = axisScroll(axis, index);
        const unscaled = (pixels + coordinate - origin + scrollOffset - scroll) / scale;
        const size = axisSize(axis, unscaled);
        const displayPixels = Math.round((isRow ? rowPixels(size) : columnPixels(size)) * scale);
        if (displayPixels === pixels) return;
        const start = isRow ? topOf(index) : leftOf(index);
        return { size, divider: start + displayPixels - scrollOffset };
    }

    function paintAxisResize() {
        const proposal = axisResizeProposal();
        resizePreview.hidden = !proposal;
        if (!proposal) return;
        const { left, top } = grid.getBoundingClientRect();
        const isRow = axisResize.axis === 'row';
        resizePreview.dataset.axis = axisResize.axis;
        resizePreview.style.left = left + grid.clientLeft + 'px';
        resizePreview.style.top = top + grid.clientTop + 'px';
        resizePreview.style.width = grid.clientWidth + 'px';
        resizePreview.style.height = grid.clientHeight + 'px';
        resizePreview.style.setProperty('--resize-divider', proposal.divider + 'px');
        resizeLabel.textContent = isRow ? 'Row ' + (axisResize.index + 1) + ' · ' + proposal.size + ' pt'
            : 'Column ' + columnName(axisResize.index) + ' · ' + proposal.size + ' characters';
    }

    function cancelAxisResize() {
        if (!axisResize) return;
        const { pointerId } = axisResize;
        axisResize = undefined;
        resizePreview.hidden = true;
        grid.removeAttribute('data-axis-resize');
        if (grid.hasPointerCapture(pointerId)) grid.releasePointerCapture(pointerId);
    }

    grid.addEventListener('pointermove', event => {
        if (event.pointerId !== axisResize?.pointerId) return;
        if (!(event.buttons & 1) || !canResizeAxis()) {
            cancelAxisResize();
            return;
        }
        axisResize.coordinate = axisResize.axis === 'row' ? event.clientY : event.clientX;
        paintAxisResize();
    });
    grid.addEventListener('pointerup', event => {
        if (event.pointerId !== axisResize?.pointerId) return;
        const { axis, position } = axisResize;
        axisResize.coordinate = axis === 'row' ? event.clientY : event.clientX;
        const proposal = canResizeAxis() && axisResizeProposal();
        cancelAxisResize();
        if (proposal) resizeAxis(axis, position, proposal.size);
    });

    function keepSizeWithEdits(size) {
        return size > 0 && (edit || dirty() || filterView || session.saveBlock || session.recoveryMessage || conflictRequiresReload);
    }

    function resizeAxis(axis, position, size) {
        if (keepSizeWithEdits(size)) {
            recordDimensions(axis, position[axis], position[axis], size);
            return;
        }
        void runStructure({
            kind: axis === 'row' ? 'rowHeight' : 'columnWidth', sheet: currentSheet.name,
            range: address(position), size
        });
    }

    function autoFitAxis(axis, index) {
        if (!canResizeAxis() || axisResize) return;
        const isRow = axis === 'row';
        const original = isRow ? rowsAt100 : columnsAt100;
        const pixels = original[index + 1] - original[index];
        if (!pixels) return;
        const layout = currentSheet.layout;
        const measured = isRow ? fitRowHeight(index) : fitColumnWidth(index);
        const fallback = isRow ? rowPixels(layout?.defaultRowHeight ?? 15) : columnPixels(layout?.defaultColumnWidth ?? 64 / 7);
        const size = axisSize(axis, measured || fallback);
        if (size && Math.round(isRow ? rowPixels(size) : columnPixels(size)) !== pixels) {
            resizeAxis(axis, { ...active, [axis]: index }, size);
        }
    }

    // Include a draft even when the cell was empty before editing. Measuring
    // it must not commit the edit or start a formula preview.
    function* fitPositions(range) {
        const key = edit?.sheet === currentSheet.name && editChanged() ? edit.address : null;
        if (key) {
            const { row, column } = parseAddress(key);
            if (conditionalRangeContains(range, row, column)) yield { key, row, column, draft: draftEntry() };
        }
        for (const position of populatedPositions(range)) if (position.key !== key) yield position;
    }

    // Measure the full formatted value, before clipping, spill or ### substitution.
    // A row or column can include populated cells well outside the virtual viewport.
    function* fitCells(range) {
        for (const { key, row, column, draft } of fitPositions(range)) {
            if (!widthOf(column) || !heightOf(row) || mergeAt({ row, column })) continue;
            const appearance = appearanceAt(key, row, column);
            const display = draft ? { raw: draft.value, numeric: draft.numeric,
                format: draft.format ?? edit.original.format } : cellDisplay(currentSheet, key);
            const { format, numeric, raw } = display;
            const text = numeric && format.numberFormat === 'general' ? generalNumber(Number(raw), 15)
                : formattedValue(display, currentSheet.date1904, appearance?.numberCode).text;
            if (!text) continue;
            const header = currentSheet.styledTables.some(table => table.header && row === table.top &&
                column >= table.left && column <= table.right);
            const bold = format.bold || header && !format.explicitNotBold;
            yield { column, text, format, appearance, bold, arrow: hasFilterArrow(row, column) };
        }
    }

    function fitColumnWidth(column) {
        if (!cellTextContext) return;
        let width = 0;
        const range = { top: 0, bottom: rowCount - 1, left: column, right: column };
        for (const { text, format, appearance, bold, arrow } of fitCells(range)) {
            const size = format.fontSize || currentSheet.defaultFormat.fontSize;
            const measure = measureFont(format.italic ? 'italic' : 'normal', bold ? 'bold' : 'normal',
                size ? size + 'pt' : baseFont + 'px', fontFamily(format) || gridFontFamily);
            const padding = (format.indent ? 3 + format.indent * 3 * measure('0') : 6) + (arrow ? filterArrowWidth : 0);
            const borders = (parseFloat(appearance?.left) || 0) + (parseFloat(appearance?.right) || 1);
            for (const line of text.split(/\r\n?|\n/)) {
                width = Math.max(width, measure(line.replaceAll('\t', '        ')) + padding + borders + 2);
            }
            if (width >= columnPixels(maximumAxisSize.column)) break;
        }
        return Math.ceil(width);
    }

    function fitRowHeight(row) {
        // Let the browser wrap all the labels at their saved widths in one layout pass.
        const probe = document.createElement('div');
        probe.className = 'axis-fit-row';
        probe.setAttribute('aria-hidden', 'true');
        const range = { top: row, bottom: row, left: 0, right: columnCount - 1 };
        for (const { column, text, format, appearance, bold, arrow } of fitCells(range)) {
            const cell = document.createElement('div');
            cell.className = 'cell';
            cell.style.width = columnsAt100[column + 1] - columnsAt100[column] + 'px';
            if (bold) cell.style.fontWeight = 'bold';
            if (format.italic) cell.style.fontStyle = 'italic';
            const label = document.createElement('span');
            label.className = 'cell-label';
            if (arrow) label.style.marginRight = filterArrowWidth + 'px';
            label.textContent = text;
            applyTextFormat(cell, label, format, 100);
            applyBorders(cell, appearance);
            cell.append(label);
            probe.append(cell);
        }
        if (!probe.childElementCount) return;
        document.body.append(probe);
        const height = probe.getBoundingClientRect().height;
        probe.remove();
        return Math.ceil(height) + 2;
    }
    grid.addEventListener('pointercancel', event => {
        if (event.pointerId === axisResize?.pointerId) cancelAxisResize();
    });
    grid.addEventListener('lostpointercapture', event => {
        if (event.target === grid && event.pointerId === axisResize?.pointerId) cancelAxisResize();
    });
    grid.addEventListener('scroll', () => {
        if (axisResize) paintAxisResize();
    }, { passive: true });
    document.addEventListener('focusout', cancelAxisResize);
    window.addEventListener('blur', cancelAxisResize);
    document.addEventListener('keydown', event => {
        if (!axisResize || event.key !== 'Escape') return;
        event.preventDefault();
        event.stopPropagation();
        cancelAxisResize();
    }, { capture: true });

    const corner = gridItem('corner', 'columnheader');
    corner.setAttribute('aria-label', 'Row numbers');
    corner.setAttribute('aria-colindex', '1');
    headers.append(corner);
    const columnHeaders = columnNames.map((_, column) => {
        const header = axisHeader('column', column);
        header.setAttribute('aria-colindex', column + 2);
        headers.append(header);
        return header;
    });
    sizeSheet();

    function originalFormat(workSheet, cellAddress, cell) {
        if (cell) return cell.format;
        const { row, column } = parseAddress(cellAddress);
        return workSheet.rowFormats.get(row) ?? workSheet.columnFormats.get(column) ?? workSheet.defaultFormat;
    }

    function originalEntry(workSheet, cellAddress) {
        const cell = workSheet.cells.get(cellAddress);
        return {
            value: cell?.formula ?? cell?.value ?? '',
            formula: cell?.formula != null,
            numeric: cell?.formula == null && (cell?.rawType === 'number' ||
                cell?.rawType == null && isNumber(cell?.value ?? '')),
            literalType: cell?.rawType === 'number' ? 'number'
                : cell?.rawType === 'string' && cell.value === '' ? 'string' : undefined,
            format: originalFormat(workSheet, cellAddress, cell)
        };
    }

    function entryAt(workSheet, cellAddress) {
        return pending.get(workSheet.name)?.get(cellAddress) ?? originalEntry(workSheet, cellAddress);
    }

    function recoveryCell(entry) {
        const { bold, italic, color, fill, numberFormat, currency, decimals, underline, strike, wrap, horizontal, vertical,
            fontName, fontSize } = entry.format;
        const contents = entry.formula ? 'Formula: ' + (entry.value.startsWith('=') ? '' : '=') + entry.value
            : isBlankEntry(entry) ? 'Blank cell' : entry.value === '' ? 'Empty text'
            : entry.numeric ? 'Number: ' + entry.value
            : storedNumberPattern.test(entry.value) ? 'Text: ' + entry.value + "\nTo enter as text, type: '" + entry.value
            : 'Value: ' + entry.value;
        return contents + '\nFormat: ' + [
            bold ? 'bold' : 'regular weight', italic ? 'italic' : 'upright',
            'text color ' + color, 'fill ' + fill, 'number format ' + (entry.format.numberCode ?? numberFormat),
            'indent ' + entry.format.indent,
            ...borderProperties.map(property => {
                const stroke = entry.format[property];
                return property.slice(6).toLowerCase() + ' border ' + stroke.style + (stroke.color ? ' ' + stroke.color : '');
            }),
            ...(numberFormat === 'currency' ? [currency ?? 'USD'] : []),
            ...(decimalPresets.has(numberFormat) ? [(decimals ?? 2) + ' decimal places'] : []),
            underline ? 'underline' : 'no underline', strike ? 'strikethrough' : 'no strikethrough',
            wrap ? 'wrap text' : 'no wrap', horizontal + ' horizontal alignment', vertical + ' vertical alignment',
            fontName || 'default font', fontSize ? fontSize + ' pt' : 'default font size',
        ].join(', ');
    }

    function recoveryReport() {
        const local = [];
        const comparison = [];
        const sameCommand = failedStructureCommandIsOpen();
        const formSummary = (sameCommand || structureFieldsChanged()) && structureDraftSummary();
        const draft = formSummary && (!sameCommand || formSummary !== recoveryCommand.submittedDraft) ? formSummary : '';
        const replacesCommand = draft && sameCommand;
        const latest = Boolean(recoverySheets && !recoveryCommand);
        for (const sheet of workbook?.sheets ?? []) {
            const cells = new Map(pending.get(sheet.name));
            for (const address of uncertainCells?.get(sheet.name)?.keys() ?? []) {
                if (!cells.has(address)) cells.set(address, originalEntry(sheet, address));
            }
            if (sheet.name === edit?.sheet && editChanged()) {
                cells.set(edit.address, { ...draftEntry(), format: entryAt(sheet, edit.address).format });
            }
            const savedSheet = latest ? recoverySheets.find(other => other.name === sheet.name) : sheet;
            for (const { sheet: name, axis, index, size } of dimensions.values()) {
                if (name !== sheet.name) continue;
                const heading = name + ' · ' + (axis === 'row' ? 'Row ' + index + ' height' :
                    'Column ' + columnName(index - 1) + ' width') + ': ';
                local.push(heading + (size ?? 'Default'));
                comparison.push(heading + (savedSizes(savedSheet, axis)?.[index] ?? 'Default'));
            }
            for (const [address, entry] of cells) {
                const heading = sheet.name + ' · ' + address + '\n';
                local.push(heading + recoveryCell(entry));
                const saved = originalEntry(savedSheet, address);
                const result = saved.formula ? savedSheet.cells.get(address)?.value : null;
                comparison.push(heading + recoveryCell(saved) + (result ? '\nSaved formula result: ' + result : ''));
            }
        }
        if (recoveryCommand && !replacesCommand) local.push(recoveryCommand.summary);
        if (draft) local.push(draft);
        return { local: local.join('\n\n'), comparison: comparison.join('\n\n'), latest,
            description: 'Copy or download these edits as text before reopening the workbook.' };
    }

    function sameValue(first, second) {
        return first.value === second.value && first.formula === second.formula &&
            Boolean(first.numeric) === Boolean(second.numeric) && isBlankEntry(first) === isBlankEntry(second);
    }

    function isBlankEntry(entry) {
        return entry.value === '' && !entry.formula && !entry.literalType && !entry.numeric;
    }

    function sameEntry(first, second) {
        return sameValue(first, second) && !formatDifference(first.format, second.format);
    }

    function sameFormatValue(first, second) {
        // A new border record can contain an unchanged side. Its fingerprint identifies
        // the native color even if editing another side assigned a new source ID.
        return first === second || typeof first === 'object' && first.style === second.style &&
            first.color === second.color && first.sourceFingerprint === second.sourceFingerprint;
    }

    function formatDifference(before, after) {
        if (before === after) return;
        let patch;
        for (const property of formatProperties) {
            const references = formatReferences[property];
            if (sameFormatValue(before[property], after[property]) &&
                !references?.some(reference => before[reference] !== after[reference])) continue;
            (patch ??= {})[property] = after[property];
            for (const reference of references ?? []) patch[reference] = after[reference];
        }
        return patch;
    }

    function applyEntryDifference(before, after, target) {
        const format = formatDifference(before.format, after.format);
        const { value, formula, numeric, literalType } = sameValue(before, after) ? target : after;
        return { value, formula, numeric, literalType, format: format ? { ...target.format, ...format } : target.format };
    }

    function needsPendingCalculation() {
        for (const [name, cells] of pending) {
            const worksheet = workbook.sheets.find(sheet => sheet.name === name);
            if (!worksheet) continue;
            for (const [cellAddress, entry] of cells) {
                if ((workbook.hasPreviewTargets || entry.formula) && !sameValue(entry, originalEntry(worksheet, cellAddress))) return true;
            }
        }
        return false;
    }

    function resetPendingCalculation({ discardDisplayResults = false, skipPreview = false } = {}) {
        const previous = pendingCalculation;
        if (previous) {
            clearTimeout(previous.timer);
            previous.controller.abort();
        }
        pendingCalculation = undefined;
        if (needsPendingCalculation()) {
            const base = workbook;
            // Hold at most one preview for grid painting. An empty object allows the saved view.
            let displayResults;
            if (!discardDisplayResults && !conflictRequiresReload) {
                displayResults = previous?.base !== base ? {}
                    : previous.sheets ? { sheets: previous.sheets, changes: previous.changes } : previous.displayResults;
            }
            const calculation = { base, controller: new AbortController(), displayResults, state: 'stale' };
            pendingCalculation = calculation;
            if (!submittedChanges && !conflictRequiresReload && !skipPreview) {
                calculation.state = 'pending';
                calculation.timer = setTimeout(() => calculatePending(calculation), previewDelay);
            }
        }
        return Boolean(previous?.sheets) || previous?.state !== pendingCalculation?.state ||
            previous?.displayResults !== pendingCalculation?.displayResults;
    }

    async function calculatePending(calculation) {
        const { base, controller: { signal } } = calculation;
        const inputs = pending;
        try {
            const changes = cellChanges(inputs, base).filter(change => !change.formatOnly);
            const preview = await client.preview(base.version, changes, base.csrfToken, signal);
            if (signal.aborted) return;
            if (preview.version === base.version) {
                const sheets = new Map(preview.sheets.map(({ name, cells, charts, invalidFormulas }) =>
                    [name, { cells: new Map(cells.map(cell => [cell.address, cell])), charts,
                        invalidFormulas: new Set(invalidFormulas) }]));
                calculation.rejected = undefined;
                for (const [sheet, result] of sheets) {
                    for (const cell of result.invalidFormulas) {
                        const entry = inputs.get(sheet)?.get(cell);
                        if (entry?.formula) {
                            calculation.rejected = { sheet, address: cell, value: entry.value };
                            break;
                        }
                    }
                    if (calculation.rejected) break;
                }
                let hasLimitedCalculations = false;
                for (const worksheet of base.sheets) {
                    const sheet = sheets.get(worksheet.name);
                    if (sheet) sheet.hasLimitedCalculations = hasOmittedResults(worksheet, sheet.cells);
                    hasLimitedCalculations ||= sheet?.hasLimitedCalculations ?? worksheet.hasLimitedCalculations;
                }
                calculation.sheets = sheets;
                calculation.changes = inputs;
                calculation.hasLimitedCalculations = hasLimitedCalculations;
            }
            calculation.state = 'stale';
        } catch {
            if (signal.aborted) return;
            calculation.state = 'failed';
        }
        const hadDisplayResults = Boolean(calculation.displayResults);
        calculation.displayResults = undefined;
        if (calculation.sheets || hadDisplayResults) renderPendingResults();
        else updateCalculationStatus();
        updateNotice();
        updateSaveStatus();
    }

    function updatingFormulaResult(worksheet, cellAddress, resultState) {
        const fallback = pendingCalculation?.displayResults;
        if (!fallback || (resultState !== 'pending' && resultState !== 'stale')) return undefined;
        const entry = entryAt(worksheet, cellAddress);
        const saved = worksheet.cells.get(cellAddress);
        const previous = fallback.changes?.get(worksheet.name)?.get(cellAddress);
        if (!entry.formula || entry.value !== (previous ? previous.formula && previous.value : saved?.formula)) return undefined;
        const result = fallback.sheets ? fallback.sheets.get(worksheet.name)?.cells.get(cellAddress)
            : saved?.calculated ? saved : undefined;
        return result?.resultType != null ? result : undefined;
    }

    function hasOmittedResults(worksheet, results) {
        const changes = pending.get(worksheet.name);
        for (const cellAddress of worksheet.resultAddresses) {
            if (results.has(cellAddress)) continue;
            const change = changes?.get(cellAddress);
            if (!change || change.formula || sameValue(change, originalEntry(worksheet, cellAddress))) return true;
        }
        for (const [cellAddress, entry] of changes ?? []) {
            if (entry.formula && !results.has(cellAddress)) return true;
        }
        return false;
    }

    function renderPendingResults() {
        refreshFilter();
        indexMatches(false);
        refreshVisibleCells([], true);
        renderCharts();
        if (!dragging) updateSummary(bounds());
        updateFindControls();
        updateCalculationStatus();
    }

    function displayDate(number, date1904, fallback) {
        const day = Math.floor(number);
        if (day < 0) return fallback;
        // Excel's 1900 date system reserves serial 60 for a fictitious leap day.
        if (!date1904 && day === 60) return '1900-02-29';
        const offset = !date1904 && day > 60 ? day - 1 : day;
        const date = new Date((date1904 ? dateEpoch1904 : dateEpoch) + offset * millisecondsPerDay);
        return date.getUTCFullYear() <= 9999 ? date.toISOString().slice(0, 10) : fallback;
    }

    // Date.UTC normalizes impossible dates and Date.parse guesses ambiguous ones.
    // Validate the calendar date before converting it to an Excel day number.
    function dateSerial(text, date1904) {
        const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text);
        const local = !iso && /^(\d{1,2})([-./])(\d{1,2})\2(\d{4})$/.exec(text);
        if (!iso && !local) return;
        const year = Number(iso ? iso[1] : local[4]);
        let month = Number(iso ? iso[2] : local[3]);
        let day = Number(iso ? iso[3] : local[1]);
        if (local && day <= 12) {
            const monthFirst = month > 12 || new Intl.DateTimeFormat().formatToParts(new Date(2000, 0, 2))
                .find(part => part.type === 'month' || part.type === 'day')?.type === 'month';
            if (monthFirst) [day, month] = [month, day];
        }
        if (year < (date1904 ? 1904 : 1900)) return;
        if (year === 1900 && month === 2 && day === 29) return 60;
        const utc = Date.UTC(year, month - 1, day);
        const date = new Date(utc);
        if (month !== date.getUTCMonth() + 1 || day !== date.getUTCDate()) return;
        const days = (utc - (date1904 ? dateEpoch1904 : dateEpoch)) / millisecondsPerDay;
        return !date1904 && days >= 60 ? days + 1 : days;
    }

    function dateEntry(value, format, worksheet, cellAddress) {
        const serial = dateSerial(value, worksheet.date1904);
        if (serial != null) return { value: String(serial), numeric: true, formula: false,
            format: changeNumberPreset(format, cellAddress, 'date') };
    }

    function hasFormulaOutput(cell) {
        return cell?.formula != null || Boolean(cell?.calculated) || cell?.resultType != null || cell?.rawType === 'formula';
    }

    const formulaResultMessages = {
        fixed: 'Showing a fixed imported result.',
        saved: 'Showing the formula result saved in the workbook.',
        unavailable: 'Formula result unavailable in the browser.',
        pending: 'Formula result pending.',
        stale: 'Formula preview is stale. No current result.',
        failed: 'Formula preview failed. No current result.'
    };
    const calculationMessages = {
        pending: 'Calculation preview pending.',
        stale: 'Calculation preview is stale.',
        failed: 'Calculation preview failed.'
    };
    const updatingFormulaMessage = 'Updating formula. Showing the previous result.';

    function calculationState(worksheet) {
        return pendingCalculation?.sheets?.has(worksheet.name) ? undefined : pendingCalculation?.state;
    }

    function updateCalculationStatus() {
        const state = currentSheet && calculationState(currentSheet);
        const selectedAddress = currentSheet && hasVisibleSelection() && address(active);
        const selected = selectedAddress && cellDisplay(currentSheet, selectedAddress).resultState;
        const updating = updatingFormulaResult(currentSheet, selectedAddress, selected);
        const message = updating ? updatingFormulaMessage : formulaResultMessages[selected] ?? '';
        if (formulaResultStatus.textContent !== message) formulaResultStatus.textContent = message;
        grid.classList.toggle('preview-unresolved', Boolean(state));

        const sheetLimited = pendingCalculation?.sheets?.get(currentSheet?.name)?.hasLimitedCalculations ??
            currentSheet?.hasLimitedCalculations;
        const workbookLimited = pendingCalculation?.hasLimitedCalculations ?? workbook?.hasLimitedCalculations;
        const limited = sheetLimited || currentSheet?.validations.length > 0 && workbookLimited;
        const previewMessage = state === selected ? '' : state === 'stale' && pendingCalculation.displayResults
            ? 'Waiting for the workbook save to update formulas.' : calculationMessages[state] ?? '';
        const fixedCount = workbook?.fixedImportedResultCount;
        const fixedMessage = fixedCount === 1 ? '1 imported result in this workbook does not recalculate.'
            : fixedCount ? fixedCount + ' imported results in this workbook do not recalculate.' : '';
        const hint = [previewMessage, limited ? 'Some calculations may need Excel.' : '', fixedMessage].filter(Boolean).join(' ');
        if (sheetCalculationStatus.textContent !== hint) sheetCalculationStatus.textContent = hint;
    }

    function cellDisplay(workSheet, cellAddress) {
        const cell = workSheet.cells.get(cellAddress);
        const original = originalEntry(workSheet, cellAddress);
        const entry = pending.get(workSheet.name)?.get(cellAddress) ?? original;
        const edited = !sameValue(entry, original);
        const formulaOutput = entry.formula || !edited && hasFormulaOutput(cell);
        if (formulaOutput) {
            const fixed = !edited && cell?.fixedImportedResult === true;
            const result = fixed ? cell : pendingCalculation ? pendingCalculation.sheets?.get(workSheet.name)?.cells.get(cellAddress)
                : cell?.calculated || cell?.resultType != null ? cell : undefined;
            const raw = result?.value ?? (entry.formula || !pendingCalculation ? entry.value : '');
            let resultState;
            if (fixed) resultState = 'fixed';
            else if (!result) resultState = calculationState(workSheet) ?? 'unavailable';
            else if (!pendingCalculation && !cell.calculated) resultState = 'saved';
            return { raw, numeric: result?.resultType === 'number' && isNumber(raw), format: entry.format,
                rawType: result?.resultType ?? 'formula', resultState, formulaOutput };
        }
        const raw = entry.value;
        const numeric = entry.numeric && raw.trim() !== '' && Number.isFinite(Number(raw));
        return { raw, numeric, format: entry.format, rawType: edited ? entry.literalType ?? null : cell?.rawType };
    }

    function parseNumericSection(code, negative = false) {
        const red = negative && /^\[red\]/i.test(code);
        if (red) code = code.slice(5);
        const parentheses = negative && code.startsWith('(') && code.endsWith(')');
        if (parentheses) code = code.slice(1, -1);
        const pattern = /^(#,##)?0(?:\.(0{1,8}))?(%|"[^"]{0,32}")?$/.exec(code);
        if (!pattern) return undefined;
        const [, grouping, decimals, suffix] = pattern;
        const digits = decimals?.length ?? 0;
        const formatter = new Intl.NumberFormat('en-US', {
            useGrouping: Boolean(grouping), minimumFractionDigits: digits, maximumFractionDigits: digits,
            style: suffix === '%' ? 'percent' : 'decimal'
        });
        return { formatter, suffix: suffix?.startsWith('"') ? suffix.slice(1, -1) : '', parentheses, red };
    }

    function parseCustomNumberFormat(code) {
        // Check the whole code first so a supported quoted suffix can contain a literal semicolon.
        const single = parseNumericSection(code);
        if (single) return [single];
        const sections = code.split(';', 4);
        if (sections.length < 2 || sections.length > 3) return undefined;
        const parsed = sections.map((section, index) => parseNumericSection(section, index === 1));
        return parsed.every(Boolean) ? parsed : undefined;
    }

    function numberSections(code) {
        if (!customNumberFormats.has(code)) customNumberFormats.set(code, parseCustomNumberFormat(code));
        return customNumberFormats.get(code);
    }

    function validNumberCode(code) {
        return typeof code === 'string' && code.length <= 64 && !/[\p{Cc}\p{Cs}\ufffe\uffff]/u.test(code) &&
            (code === 'mmm' || code === 'dd mmm yyyy' || Boolean(numberSections(code)));
    }

    function unsupportedNumberFormat(format) {
        return format.numberFormat === 'custom' && !format.numberCode;
    }

    function formatNumber(value, { numberFormat, decimals = 2, currency = 'USD', grouped }) {
        const key = numberFormat + decimals + (grouped ? ',' : '');
        if (!numberFormats.has(key)) {
            numberFormats.set(key, new Intl.NumberFormat('en-US', {
                style: numberFormat === 'percent' ? 'percent' : 'decimal',
                useGrouping: numberFormat === 'currency' || Boolean(grouped),
                minimumFractionDigits: decimals, maximumFractionDigits: decimals
            }));
        }
        const formatter = numberFormats.get(key);
        if (numberFormat !== 'currency') return formatter.format(value);
        // Match the workbook's fixed prefixes even where several currencies share a symbol.
        const prefix = currencySymbols[currency] ?? currency + ' ';
        return (value < 0 ? '-' : '') + prefix + formatter.format(Math.abs(value));
    }

    function formattedValue({ raw, numeric, format, rawType }, date1904, numberCode) {
        const { numberFormat } = format;
        numberCode = format.numberCode ?? numberCode;
        if (numberFormat === 'date') {
            if (numeric) return { text: displayDate(Number(raw), date1904, raw) };
            if (rawType === 'date' && /^\d{4}-\d{2}-\d{2}(?:$|T)/.test(raw)) return { text: raw.slice(0, 10) };
        } else if (numeric && decimalPresets.has(numberFormat)) {
            return { text: formatNumber(Number(raw) || 0, format) };
        } else if (numeric && numberFormat === 'custom' && typeof numberCode === 'string' && numberCode) {
            const number = Number(raw);
            if (numberCode === 'mmm' || numberCode === 'dd mmm yyyy') {
                const date = displayDate(number, date1904, '');
                if (!date) return { text: raw };
                const month = shortMonths[Number(date.slice(5, 7)) - 1];
                return { text: numberCode === 'mmm' ? month : date.slice(8, 10) + ' ' + month + ' ' + date.slice(0, 4) };
            }
            const sections = numberSections(numberCode);
            if (sections) {
                const [positive, negative, zero] = sections;
                const { formatter, suffix, parentheses, red } = (number < 0 ? negative : number === 0 ? zero : null) ?? positive;
                const value = formatter.format(negative ? Math.abs(number) : number) + suffix;
                return { text: parentheses ? '(' + value + ')' : value, red };
            }
        }
        return { text: raw };
    }

    function generalNumber(number, precision) {
        return String(Number(number.toPrecision(precision))).replace('e', 'E');
    }

    function fitNumber(number, full, fits) {
        if (fits(full)) return full;
        if (number !== undefined) {
            const wholeDigits = Math.max(0, Math.floor(Math.log10(Math.abs(number))) + 1);
            if (!Number.isInteger(number)) {
                for (let precision = 14; precision > wholeDigits && precision > 0; precision--) {
                    const text = generalNumber(number, precision);
                    if (fits(text)) return text;
                }
            }
            if (number !== 0) {
                for (let decimals = Math.min(13, full.length - 1); decimals >= 0; decimals--) {
                    const [mantissa, exponent] = number.toExponential(decimals).split('e');
                    const text = Number(mantissa) + 'E' + exponent;
                    if (fits(text)) return text;
                }
            }
        }
        return ['###', '##', '#'].find(fits) ?? '#';
    }

    function cellTextWidth(cell) {
        if (!cellTextContext) return () => 0;
        const { style } = cell;
        return measureFont(
            style.getPropertyValue('--conditional-italic') || style.fontStyle || 'normal',
            style.getPropertyValue('--conditional-weight') || style.fontWeight || 'normal',
            style.fontSize || baseFont * zoom / 100 + 'px',
            style.fontFamily || gridFontFamily);
    }

    function measureFont(italic, weight, size, family) {
        cellTextContext.font = [italic, weight, size, family].join(' ');
        return text => cellTextContext.measureText(text).width;
    }

    function readOnlySheet(workSheet) {
        return !workbook?.canEdit || !workSheet || workSheet.readOnly;
    }

    function validationAt(workSheet, cellAddress) {
        if (!workSheet.validations?.length) return undefined;
        const { row, column } = parseAddress(cellAddress);
        return workSheet.validations.find(rule => rule.ranges.some(range =>
            row + 1 >= range.startRow && row + 1 <= range.endRow &&
            column + 1 >= range.startColumn && column + 1 <= range.endColumn));
    }

    function containsValidation({ top, bottom, left, right }, worksheet = currentSheet) {
        return worksheet.validations.some(rule => rule.ranges.some(({ startRow, endRow, startColumn, endColumn }) =>
            startRow <= bottom + 1 && endRow > top && startColumn <= right + 1 && endColumn > left));
    }

    // The server can shift literal lists and numeric bounds. A list bound to cells
    // or a defined name could also reference the sheet being changed.
    function hasValidationReferences(worksheet) {
        return worksheet.validations.some(rule => rule.choices && !rule.literalList);
    }

    function readOnlyCell(workSheet, cellAddress) {
        if (readOnlySheet(workSheet)) return true;
        if (workSheet.internalLinks.has(cellAddress) || workSheet.links.has(cellAddress)) return true;
        const cell = workSheet.cells.get(cellAddress);
        if (cell) return cell.readOnly || cell.fixedImportedResult === true;
        return rangeIndexContains(workSheet.readOnlyRows, cellAddress);
    }

    function updateInputNavigation() {
        const enabled = !readOnlySheet(currentSheet) && currentSheet.validations.length > 0;
        inputColumns = enabled ? indexInputColumns(currentSheet) : undefined;
        inputNavigation.hidden = !enabled;
        grid.setAttribute('aria-describedby', enabled ? 'range-help keyboard-help input-navigation-help' : 'range-help keyboard-help');
        toolbar.setAttribute('aria-describedby', enabled ? 'input-restriction' : 'workbook-tool-help');
        if (!enabled) {
            inputNavigationHelp.textContent = '';
            return;
        }
        let count = 0;
        for (const spans of inputColumns) {
            for (const { top, bottom } of spans ?? []) count += bottom - top + 1;
        }
        previousInput.disabled = nextInput.disabled = !count;
        inputNavigationHelp.textContent = count
            ? 'Use Tab or Shift+Tab between inputs.'
            : 'There are no visible inputs.';
        const label = element('input-count');
        label.textContent = count ? `${count.toLocaleString()} editable input${count === 1 ? '' : 's'}` : 'No visible inputs';
        label.title = inputNavigationHelp.textContent;
    }

    function indexInputColumns(worksheet) {
        const validations = worksheet.validations.flatMap(rule => indexRanges(rule.ranges, 'validation'));
        const columnValidations = columnNames.map((_, column) => widthOf(column)
            ? validations.filter(range => column >= range.left && column <= range.right) : []);
        if (!columnValidations.some(ranges => ranges.length)) return [];
        const hiddenRows = [];
        for (let row = 0; row < rowCount; row++) {
            if (heightOf(row)) continue;
            if (hiddenRows.at(-1)?.bottom === row - 1) hiddenRows.at(-1).bottom = row;
            else hiddenRows.push({ top: row, bottom: row });
        }
        const points = columnValidations.map(ranges => ranges.length ? [] : undefined);
        for (const [key, cell] of worksheet.cells) {
            const excluded = cell.readOnly || hasFormulaOutput(cell) || worksheet.links.has(key);
            if (!excluded && !worksheet.readOnlyRows.length) continue;
            const { row, column } = parseAddress(key);
            if (columnValidations[column].some(range => row >= range.top && row <= range.bottom)) {
                points[column].push({ row, kind: excluded ? 'excluded' : 'explicit' });
            }
        }
        for (const key of worksheet.internalLinks.keys()) {
            const { row, column } = parseAddress(key);
            points[column]?.push({ row, kind: 'excluded' });
        }

        // Sweep only range boundaries and stored cells. A full-height input column needs one span.
        return points.map((columnPoints, column) => {
            if (!columnPoints) return;
            const events = new Map();
            const counts = { validated: 0, restricted: 0, excluded: 0, explicit: 0 };
            const changeAt = (row, kind, delta) => {
                if (!events.has(row)) events.set(row, {});
                const changes = events.get(row);
                changes[kind] = (changes[kind] ?? 0) + delta;
            };
            const add = (top, bottom, kind) => {
                if (top > bottom) return;
                changeAt(top, kind, 1);
                changeAt(bottom + 1, kind, -1);
            };
            for (const { top, bottom } of columnValidations[column]) add(top, bottom, 'validated');
            for (const range of worksheet.readOnlyRows) {
                if (column >= range.left && column <= range.right) add(range.top, range.bottom, 'restricted');
            }
            for (const { anchor, bottom, right } of worksheet.merges) {
                if (column >= anchor.column && column <= right) {
                    add(anchor.row + Number(column === anchor.column), bottom, 'excluded');
                }
            }
            for (const { top, bottom } of hiddenRows) add(top, bottom, 'excluded');
            for (const { row, kind } of columnPoints) add(row, row, kind);

            const spans = [];
            let start;
            for (const row of [...events.keys()].sort((first, second) => first - second)) {
                for (const [kind, delta] of Object.entries(events.get(row))) counts[kind] += delta;
                // Match readOnlyCell: a stored cell's flag takes precedence over read-only ranges.
                const eligible = counts.validated && !counts.excluded && (!counts.restricted || counts.explicit);
                if (eligible && start === undefined) start = row;
                else if (!eligible && start !== undefined) {
                    spans.push({ top: start, bottom: row - 1 });
                    start = undefined;
                }
            }
            return spans;
        });
    }

    function inputRow(spans, row, step) {
        let low = 0;
        let high = spans.length;
        while (low < high) {
            const middle = Math.floor((low + high) / 2);
            const before = step > 0 ? spans[middle].bottom < row : spans[middle].top <= row;
            if (before) low = middle + 1;
            else high = middle;
        }
        const span = spans[step > 0 ? low : low - 1];
        return span && (step > 0 ? Math.max(row, span.top) : Math.min(row, span.bottom));
    }

    function selectInput(step) {
        let nearest;
        let wrapped;
        const closer = (position, other) => !other || step * (positionIndex(position) - positionIndex(other)) < 0;
        for (const [column, spans] of inputColumns.entries()) {
            if (!spans?.length) continue;
            const from = active.row + ((column - active.column) * step <= 0 ? step : 0);
            const row = inputRow(spans, from, step);
            if (row !== undefined && closer({ row, column }, nearest)) nearest = { row, column };
            const edge = { row: step > 0 ? spans[0].top : spans.at(-1).bottom, column };
            if (closer(edge, wrapped)) wrapped = edge;
        }
        if (nearest || wrapped) select(nearest ?? wrapped);
    }

    for (const [button, step] of [[previousInput, -1], [nextInput, 1]]) {
        button.addEventListener('click', () => {
            if (inputNavigation.hidden || button.disabled) return;
            if (!finishEdit()) {
                edit?.input.focus({ preventScroll: true });
                return;
            }
            leaveGrid = false;
            selectInput(step);
            grid.focus({ preventScroll: true });
        });
    }

    function rangeIndexContains(ranges, cellAddress) {
        if (!ranges.length) return false;
        const { row, column } = parseAddress(cellAddress);
        return ranges.some(range => conditionalRangeContains(range, row, column));
    }

    function renderedCell({ row, column }) {
        return renderedRows.get(row)?.cells.get(column);
    }

    function updateActiveDescendant() {
        updateContextHeaderStops();
        const id = renderedCell(active)?.id ?? null;
        if (grid.getAttribute('aria-activedescendant') === id) return;
        if (id) grid.setAttribute('aria-activedescendant', id);
        else grid.removeAttribute('aria-activedescendant');
    }

    function setCellSelected(cell, selected) {
        cell.classList.toggle('selected', selected);
        cell.setAttribute('aria-selected', selected);
    }

    function cellInRange(cell, row, column, { top, bottom, left, right, exact }) {
        if (row < top || row > bottom || column < left || column > right) return false;
        if (!exact || cell.getAttribute('aria-readonly') !== 'true') return true;
        const rowSpan = Number(cell.getAttribute('aria-rowspan')) || 1;
        const columnSpan = Number(cell.getAttribute('aria-colspan')) || 1;
        return row + rowSpan - 1 <= bottom && column + columnSpan - 1 <= right;
    }

    function outsideSpan(first, last, otherFirst, otherLast, update) {
        for (let index = first; index <= Math.min(last, otherFirst - 1); index++) update(index);
        for (let index = Math.max(first, otherLast + 1); index <= last; index++) update(index);
    }

    function paintRangeDifference(range, other, selected) {
        const { top, bottom, left, right } = range;
        const { top: otherTop, bottom: otherBottom, left: otherLeft, right: otherRight } =
            other ?? { top: Infinity, bottom: Infinity, left: Infinity, right: Infinity };
        outsideSpan(left, right, otherLeft, otherRight, column => columnHeaders[column].classList.toggle('selected', selected));
        for (const [row, rendered] of renderedRows) {
            if (row < top || row > bottom) continue;
            const otherIncludesRow = row >= otherTop && row <= otherBottom;
            if (!otherIncludesRow) rendered.header?.classList.toggle('selected', selected);
            for (const [column, cell] of rendered.cells) {
                if (!cellInRange(cell, row, column, range) || (other && cellInRange(cell, row, column, other))) continue;
                setCellSelected(cell, selected);
            }
        }
    }

    function renderSelection(force = false) {
        selection.hidden = !hasVisibleSelection();
        let { top, bottom, left, right } = bounds();
        const activeMerge = mergeAt(active);
        const exact = Boolean(end.rangeOrigin);
        if (!exact) {
            for (const merge of [activeMerge, mergeAt(end)]) {
                if (!merge) continue;
                bottom = Math.max(bottom, merge.bottom);
                right = Math.max(right, merge.right);
            }
        }
        const changed = !paintedRange || paintedRange.top !== top || paintedRange.bottom !== bottom ||
            paintedRange.left !== left || paintedRange.right !== right || paintedRange.exact !== exact;
        if (changed) {
            const range = { top, bottom, left, right, exact };
            if (paintedRange) paintRangeDifference(paintedRange, range, false);
            paintRangeDifference(range, paintedRange, true);
            paintedRange = range;
        }
        if (changed || force) placeRange(selection, { top, bottom, left, right });
        const activeChanged = !paintedActive || paintedActive.row !== active.row || paintedActive.column !== active.column;
        if (activeChanged) {
            if (paintedActive) renderedCell(paintedActive)?.classList.remove('active');
            renderedCell(active)?.classList.add('active');
            paintedActive = active;
        }
    }

    // The pinned and scrolling parts of a range meet at the pane edge. Only the
    // scrolling part can shrink. Clip overlays that scroll behind a frozen cell.
    function projectSpan(start, size, edge, scroll) {
        if (start >= edge) return { start, size, clip: Math.max(0, edge + scroll - start) };
        const pinned = Math.min(size, edge - start);
        return { start: start + scroll, size: Math.max(pinned, size - scroll), clip: 0 };
    }

    function projectBox({ top, left, width, height }, { scrollLeft, scrollTop }) {
        return {
            x: projectSpan(left, width, leftOf(frozenColumns), scrollLeft),
            y: projectSpan(top, height, topOf(frozenRows), scrollTop)
        };
    }

    function placeBox(layer, box, scroll = grid) {
        const { x, y } = projectBox(box, scroll);
        layer.style.top = y.start + 'px';
        layer.style.left = x.start + 'px';
        layer.style.width = x.size + 'px';
        layer.style.height = y.size + 'px';
        layer.style.clipPath = (frozenRows || frozenColumns) && (x.clip || y.clip)
            ? `inset(${y.clip}px 0 0 ${x.clip}px)` : '';
    }

    function rangeBox({ top, bottom, left, right }) {
        return {
            top: topOf(top), left: leftOf(left),
            width: leftOf(right + 1) - leftOf(left), height: topOf(bottom + 1) - topOf(top)
        };
    }

    function placeRange(layer, range, scroll) {
        placeBox(layer, rangeBox(range), scroll);
    }

    function activeBox() {
        const { row, column } = active;
        const merge = mergeAt(active);
        return rangeBox({ top: row, left: column, bottom: merge?.bottom ?? row, right: merge?.right ?? column });
    }

    function positionReferences(scroll = { scrollLeft: grid.scrollLeft, scrollTop: grid.scrollTop }) {
        for (const outline of formulaReferences.children) {
            if (!referenceBoxes.has(outline)) {
                const { top, left, width, height } = outline.style;
                referenceBoxes.set(outline, { top: parseFloat(top), left: parseFloat(left),
                    width: parseFloat(width), height: parseFloat(height) });
            }
            placeBox(outline, referenceBoxes.get(outline), scroll);
        }
    }

    function sizeSplitMerges(scroll) {
        for (const { anchor, right, bottom } of renderedWindow.crossings) {
            const cell = renderedCell(anchor);
            const box = rangeBox({ top: anchor.row, left: anchor.column, bottom, right });
            const { x, y } = projectBox(box, scroll);
            cell.style.width = x.size + 'px';
            cell.style.height = y.size + 'px';
        }
    }

    function renderGrid(force = false) {
        if (!currentSheet || grid.hidden) {
            if (force) {
                renderedRows.clear();
                renderedWindow = undefined;
                rows.replaceChildren();
                updateActiveDescendant();
            }
            return;
        }
        const resized = sizePanes();
        const { scrollLeft, scrollTop, clientWidth, clientHeight } = grid;
        const scroll = { scrollLeft, scrollTop };
        if (resized || frozenRows || frozenColumns) {
            if (paintedRange) placeRange(selection, paintedRange, scroll);
            if (fillDrag?.target) placeRange(fillPreview, fillDrag.target, scroll);
            if (edit?.input === editor) placeBox(editor, activeBox(), scroll);
            positionReferences(scroll);
        }
        force ||= resized;
        const firstRow = Math.max(frozenRows, indexAt(rowOffsets, scrollTop + topOf(frozenRows)) - 2);
        const lastRow = clamp(indexAt(rowOffsets, scrollTop + clientHeight) + 2, rowCount);
        const firstColumn = Math.max(frozenColumns, indexAt(columnOffsets, scrollLeft + leftOf(frozenColumns)) - 1);
        const lastColumn = clamp(indexAt(columnOffsets, scrollLeft + clientWidth) + 1, columnCount);
        const sameColumns = renderedWindow?.firstColumn === firstColumn && renderedWindow.lastColumn === lastColumn;
        if (!force && sameColumns && renderedWindow.firstRow === firstRow && renderedWindow.lastRow === lastRow) {
            sizeSplitMerges(scroll);
            return;
        }
        if (force) {
            renderedRows.clear();
            rows.replaceChildren();
        }
        renderedWindow = { firstRow, lastRow, firstColumn, lastColumn, crossings: [] };
        const visibleRows = new Map();
        const columns = [];
        for (let column = 0; column <= lastColumn; column++) {
            if ((column < frozenColumns || column >= firstColumn) && widthOf(column)) columns.push(column);
        }
        // Jump over both the scrolled gap and hidden runs, including inside large freezes.
        for (const [first, last] of [[0, frozenRows - 1], [firstRow, lastRow]]) {
            for (let row = first; row <= last; row++) {
                if (!heightOf(row)) row = indexAt(rowOffsets, topOf(row));
                if (row <= last && heightOf(row)) visibleRows.set(row, { merges: [], covering: [], header: true });
            }
        }
        // One pass supplies both the anchors and covered spans for the two visible bands.
        const rowIndexes = [...visibleRows.keys()];
        for (const merge of currentSheet.merges) {
            const { anchor, bottom, right } = merge;
            const { row, column } = anchor;
            if (row > lastRow || (row >= frozenRows && bottom < firstRow) ||
                column > lastColumn || (column >= frozenColumns && right < firstColumn) ||
                !cellVisible(anchor, merge)) continue;
            if (!visibleRows.has(row)) visibleRows.set(row, { merges: [], header: false });
            visibleRows.get(row).merges.push(merge);
            if ((row < frozenRows && bottom >= frozenRows) || (column < frozenColumns && right >= frozenColumns))
                renderedWindow.crossings.push(merge);
            for (const index of rowIndexes) {
                if (index > bottom) break;
                if (index >= row) visibleRows.get(index).covering.push(merge);
            }
        }
        for (const [row, rendered] of renderedRows) {
            if (visibleRows.has(row)) continue;
            rendered.node.remove();
            renderedRows.delete(row);
        }
        let next = rows.firstElementChild;
        for (const [row, band] of [...visibleRows].sort(([first], [second]) => first - second)) {
            const rendered = renderRow(row, band, columns, sameColumns);
            if (rendered.node !== next) rows.insertBefore(rendered.node, next);
            next = rendered.node.nextElementSibling;
        }
        sizeSplitMerges(scroll);
        updateActiveDescendant();
    }

    function renderRow(row, { header: showHeader, merges, covering }, columns, sameColumns) {
        let rendered = renderedRows.get(row);
        if (!rendered) {
            const node = gridItem('sheet-row', 'row');
            node.classList.toggle('frozen-row', topOf(row) < topOf(frozenRows));
            if (row < frozenRows && topOf(row + 1) === topOf(frozenRows)) node.classList.add('freeze-bottom');
            node.style.top = topOf(row) + 'px';
            node.style.height = heightOf(row) + 'px';
            node.setAttribute('aria-rowindex', row + 2);
            rendered = { row, node, cells: new Map(), tablePaint: tablePaintForRow(row) };
            renderedRows.set(row, rendered);
        }
        const { node, cells, header, merges: previousMerges } = rendered;
        if (sameColumns && Boolean(header) === showHeader && previousMerges?.length === merges.length &&
            merges.every((merge, index) => previousMerges[index] === merge)) return rendered;
        rendered.merges = merges;
        if (showHeader && !header) {
            const number = axisHeader('row', row);
            number.dataset.row = row;
            number.setAttribute('aria-colindex', '1');
            number.classList.toggle('selected', row >= paintedRange.top && row <= paintedRange.bottom);
            node.prepend(number);
            rendered.header = number;
        } else if (!showHeader && header) {
            header.remove();
            rendered.header = undefined;
        }
        const visibleCells = new Map(merges.map(merge => [merge.anchor.column, merge]));
        if (showHeader) {
            for (const column of columns) {
                if (!covering.some(({ anchor, right }) => column >= anchor.column && column <= right))
                    visibleCells.set(column, null);
            }
        }
        for (const [column, cell] of cells) {
            if (visibleCells.has(column)) continue;
            cell.remove();
            cells.delete(column);
        }
        let next = rendered.header ? rendered.header.nextElementSibling : node.firstElementChild;
        for (const [column, merge] of [...visibleCells].sort(([first], [second]) => first - second)) {
            let cell = cells.get(column);
            if (!cell) {
                cell = renderCell(row, column, merge?.bottom ?? row, merge?.right ?? column);
                cells.set(column, cell);
            }
            if (cell !== next) node.insertBefore(cell, next);
            next = cell.nextElementSibling;
        }
        paintRowLabels(rendered);
        return rendered;
    }

    function renderCell(row, column, bottom, right) {
        const cellAddress = address({ row, column });
        const appearance = appearanceAt(cellAddress, row, column);
        const cell = gridItem('cell', 'gridcell');
        const label = gridItem('cell-label', 'presentation');
        cell.append(label);
        cell.id = cellId(cellAddress);
        if (hasFilterArrow(row, column)) {
            label.style.marginRight = filterArrowWidth + 'px';
            cell.append(filterArrow(column));
        }
        if (leftOf(column) < leftOf(frozenColumns)) {
            cell.classList.add('frozen-column');
            if (leftOf(right + 1) === leftOf(frozenColumns)) cell.classList.add('freeze-right');
        }
        cell.dataset.row = row;
        cell.dataset.column = column;
        cell.style.left = leftOf(column) + 'px';
        cell.style.width = leftOf(right + 1) - leftOf(column) + 'px';
        cell.style.height = topOf(bottom + 1) - topOf(row) + 'px';
        cell.setAttribute('aria-colindex', column + 2);
        const link = currentSheet.internalLinks.get(cellAddress);
        if (link) {
            cell.classList.add('internal-link');
            cell.setAttribute('aria-keyshortcuts', internalLinkKeys(link));
        } else if (currentSheet.links.has(cellAddress)) {
            cell.classList.add('external-link');
            cell.setAttribute('aria-keyshortcuts', linkShortcut().aria);
        }
        if (currentSheet.notes.has(cellAddress)) {
            cell.classList.add('has-note');
            cell.append(gridItem('note-corner', 'presentation'));
            cell.setAttribute('aria-keyshortcuts', [cell.getAttribute('aria-keyshortcuts'), 'Shift+F2'].filter(Boolean).join(' '));
        }
        if (row !== bottom) cell.setAttribute('aria-rowspan', bottom - row + 1);
        if (column !== right) cell.setAttribute('aria-colspan', right - column + 1);
        if (readOnlyCell(currentSheet, cellAddress) && !canRenameHeader(currentSheet, cellAddress)) {
            cell.classList.add('read-only');
            cell.setAttribute('aria-readonly', 'true');
        }
        const inputs = inputColumns?.[column];
        if (inputColumns ? inputs && inputRow(inputs, row, 1) === row
            : !cell.hasAttribute('aria-readonly') && validationAt(currentSheet, cellAddress))
            cell.classList.add('validated-input');
        updateCellContent(cell, label, cellAddress, appearance, row, column);
        const rightEdge = right !== column && appearanceAt(address({ row, column: right }), row, right)?.right;
        const bottomEdge = bottom !== row && appearanceAt(address({ row: bottom, column }), bottom, column)?.bottom;
        if (rightEdge) cell.style.borderRight = rightEdge;
        if (bottomEdge) cell.style.borderBottom = bottomEdge;
        setCellSelected(cell, cellInRange(cell, row, column, paintedRange));
        cell.classList.toggle('active', row === paintedActive.row && column === paintedActive.column);
        cell.classList.toggle('match', matches.has(row * columnCount + column));
        return cell;
    }

    function displayedResult(logical, cellAddress) {
        const result = updatingFormulaResult(currentSheet, cellAddress, logical.resultState);
        return result ? { ...logical, raw: result.value, rawType: result.resultType,
            numeric: result.resultType === 'number' && isNumber(result.value) } : logical;
    }

    function updateCellContent(cell, label, cellAddress, appearance, row, column) {
        const logical = cellDisplay(currentSheet, cellAddress);
        const display = displayedResult(logical, cellAddress);
        const updating = display !== logical;
        const { text, red } = formattedValue(display, currentSheet.date1904, appearance?.numberCode);
        const previous = renderedDisplays.get(cell);
        const sameResult = previous && previous.raw === display.raw && previous.rawType === display.rawType &&
            previous.numeric === display.numeric && previous.formulaOutput === display.formulaOutput;
        const changed = !sameResult || previous.updating !== updating || previous.resultState !== display.resultState ||
            previous.text !== text ||
            previous.format.numberFormat !== display.format.numberFormat || previous.format.fill !== display.format.fill;
        renderedDisplays.set(cell, { ...display, text, cellAddress, updating });
        cell.classList.toggle('limited-result', Boolean(display.resultState));
        cell.classList.toggle('updating-result', updating);
        const invalid = pendingCalculation?.sheets?.get(currentSheet.name)?.invalidFormulas.has(cellAddress);
        if (invalid) cell.setAttribute('aria-invalid', 'true');
        else cell.removeAttribute('aria-invalid');
        const color = red ? 'var(--conditional-color, #ff0000)' : '';
        if (label.style.color !== color) label.style.color = color;
        cell.classList.toggle('numeric', display.numeric);
        const conditional = currentSheet.conditionalFormats;
        const refreshConditional = conditional && (changed ||
            conditional.rangeRules.some(rule => conditionalRangeContains(rule, row, column)));
        // Keep the existing paint during the update without using the previous value in range statistics.
        if (refreshConditional && !(updating && sameResult)) applyConditionalFormatting(cell, logical, row, column);
        // A save returns fresh format objects even for cells whose layout hasn't changed.
        const before = previous?.format;
        const after = display.format;
        const layoutChanged = !before || before !== after && (before.fontName !== after.fontName ||
            before.fontSize !== after.fontSize || before.wrap !== after.wrap || before.indent !== after.indent ||
            before.horizontal !== after.horizontal || before.vertical !== after.vertical ||
            before.underline !== after.underline || before.strike !== after.strike ||
            borderProperties.some(key => !sameFormatValue(before[key], after[key])));
        if (layoutChanged) {
            applyTextFormat(cell, label, display.format);
            applyBorders(cell, appearance, before, after);
        }
        const formatChanged = applyCellFormat(cell, display.format, cellAddress, row, column);
        return changed || refreshConditional || formatChanged || layoutChanged;
    }

    function applyCellFormat(cell, format, cellAddress, row, column) {
        const tablePaint = renderedRows.get(row)?.tablePaint?.find(({ left, right }) => left <= column && column <= right)?.paint;
        const headerColor = tablePaint?.color;
        const original = headerColor && originalFormat(currentSheet, cellAddress, currentSheet.cells.get(cellAddress));
        const headerBold = headerColor && !format.explicitNotBold && format.bold === original.bold;
        const bold = format.bold || headerBold ? 'bold' : '';
        const italic = format.italic ? 'italic' : '';
        const normal = currentSheet.defaultFormat;
        const usesDefaultColor = format.color === normal.color && (!format.hasColor || normal.hasColor);
        const color = headerColor && usesDefaultColor && format.color === original.color ? headerColor : format.color;
        const fill = format.fill === 'none' ? tablePaint?.fill : format.fill;
        const previous = renderedFormats.get(cell);
        if (bold === previous?.bold && italic === previous.italic && color === previous.color && fill === previous.fill) return false;
        if (bold !== (previous?.bold ?? '')) cell.style.fontWeight = bold;
        if (italic !== (previous?.italic ?? '')) cell.style.fontStyle = italic;
        if (color !== (previous?.color ?? defaultFormat.color)) cell.style.color = color === defaultFormat.color ? '' : color;
        if (fill !== previous?.fill) {
            const filled = hexColor.test(fill);
            cell.classList.toggle('has-fill', filled);
            if (filled) cell.style.setProperty('--cell-fill', fill);
            else cell.style.removeProperty('--cell-fill');
        }
        renderedFormats.set(cell, { bold, italic, color, fill });
        return true;
    }

    function paintRowLabels(rendered) {
        if (!rendered) return;
        let nextColumn = -1;
        let emptyRight = 0;
        let nextTop, nextBottom;
        // A right-to-left pass finds contiguous empty space without reading DOM dimensions.
        for (let cell = rendered.node.lastElementChild; cell && cell !== rendered.header;
            cell = cell.previousElementSibling) {
            const label = cell.firstElementChild;
            const { raw, rawType, numeric, format, formulaOutput, text, cellAddress, updating } = renderedDisplays.get(cell);
            const { style } = cell;
            const column = Number(cell.dataset.column);
            const width = parseFloat(style.width);
            const link = currentSheet.internalLinks.get(cellAddress);
            const url = currentSheet.links.get(cellAddress);
            const note = currentSheet.notes.get(cellAddress);
            const noteLabel = note ? 'Note: ' + note : '';
            const wrap = label.classList.contains('wrap');
            const general = numeric && format.numberFormat === 'general' ? Number(raw) : undefined;
            const full = general === undefined ? text : generalNumber(general, 15);
            const measure = full ? cellTextWidth(cell) : null;
            const indent = style.paddingLeft || style.paddingRight;
            const padding = indent && measure ? 3 + parseFloat(indent) * measure('0') : 6;
            const leftBorder = parseFloat(style.borderLeftWidth) || 0;
            const rightBorder = parseFloat(style.borderRightWidth) || 1;
            const arrow = hasFilterArrow(rendered.row, column);
            const innerWidth = width - padding - leftBorder - rightBorder - (arrow ? filterArrowWidth : 0);
            const contentWidth = measure?.(full) ?? 0;
            const hasLineBreakOrTab = /[\t\r\n]/.test(full);
            const plain = !arrow && !numeric && !formulaOutput && !link && !url && format.fill === 'none' &&
                !cell.classList.contains('has-fill') && !cell.classList.contains('has-conditional-fill') &&
                !cell.hasAttribute('aria-rowspan') && !cell.hasAttribute('aria-colspan') &&
                (edit?.sheet !== currentSheet.name || edit.address !== cellAddress) && !validationAt(currentSheet, cellAddress);
            // The label stays inside the source cell's top and bottom border insets.
            const top = parseFloat(style.borderTopWidth) || 0;
            const bottom = parseFloat(style.borderBottomWidth) || 1;
            const adjacent = column + 1 === nextColumn && nextColumn !== frozenColumns && top === nextTop && bottom === nextBottom;
            const spill = plain && adjacent && !style.borderRight && !wrap && !indent &&
                (!style.textAlign || style.textAlign === 'left') &&
                [null, undefined, 'string', 'text'].includes(rawType) && !hasLineBreakOrTab;
            const extra = spill ? Math.max(0, Math.min(emptyRight, Math.ceil(contentWidth - innerWidth))) : 0;
            cell.classList.toggle('spilled-text', extra > 0);
            const labelWidth = extra > 0 ? 'calc(100% + ' + extra + 'px)' : '';
            if (label.style.width !== labelWidth) label.style.width = labelWidth;

            const shown = numeric && measure ? fitNumber(general, full, value => measure(value) <= innerWidth) : full;
            if (label.textContent !== shown) label.textContent = shown;
            const accessibleLabel = note ? [full, noteLabel].filter(Boolean).join('. ') : shown !== full ? full : null;
            if (cell.getAttribute('aria-label') !== accessibleLabel) {
                if (accessibleLabel === null) cell.removeAttribute('aria-label');
                else cell.setAttribute('aria-label', accessibleLabel);
            }
            const destination = link ? 'Go to ' + link.targetSheet + '!' + address(link.target)
                : url ? 'Web link (' + linkShortcut().label + ')' : '';
            const description = [updating ? updatingFormulaMessage : '', link ? destination + '. Press Enter to open.' : destination]
                .filter(Boolean).join(' ');
            if (cell.getAttribute('aria-description') !== (description || null)) {
                if (description) cell.setAttribute('aria-description', description);
                else cell.removeAttribute('aria-description');
            }
            const needsTitle = shown !== full || !wrap && (contentWidth > innerWidth + extra || hasLineBreakOrTab);
            const tooltip = needsTitle || note ? [needsTitle && full, destination, noteLabel].filter(Boolean).join('\n') : destination;
            if (cell.title !== tooltip) {
                if (tooltip) cell.title = tooltip;
                else cell.removeAttribute('title');
            }

            const blank = plain && raw === '' && [null, undefined, 'blank'].includes(rawType) &&
                !style.borderLeft && !style.borderRight;
            emptyRight = blank ? width + (adjacent ? emptyRight : 0) : 0;
            nextColumn = column;
            nextTop = top;
            nextBottom = bottom;
        }
    }

    function tablePaintForRow(row) {
        const tables = currentSheet.styledTables;
        if (!tables.length) return undefined;
        const spans = [];
        for (const { top, bottom, left, right, header, stripe, body } of tables) {
            if (row < top || row > bottom) continue;
            const firstDataRow = top + (header ? 1 : 0);
            const paint = row < firstDataRow ? header : (row - firstDataRow) % 2 === 0 ? stripe ?? body : body;
            spans.push({ left, right, paint });
        }
        return spans.length ? spans : undefined;
    }

    function conditionalRangeContains({ top, left, bottom, right }, row, column) {
        return row >= top && row <= bottom && column >= left && column <= right;
    }

    function conditionalRangeStats(rule, percentile) {
        const cached = conditionalStats.get(rule);
        if (cached) return cached;

        let min = Infinity;
        let max = -Infinity;
        const values = percentile == null ? null : [];
        for (let row = rule.top; row <= rule.bottom; row++) {
            for (let column = rule.left; column <= rule.right; column++) {
                const display = cellDisplay(currentSheet, address({ row, column }));
                if (!display.numeric) continue;
                const value = Number(display.raw);
                min = Math.min(min, value);
                max = Math.max(max, value);
                values?.push(value);
            }
        }
        let midpoint;
        if (values?.length) {
            values.sort((a, b) => a - b);
            const rank = percentile / 100 * (values.length - 1);
            const lower = Math.floor(rank);
            const fraction = rank - lower;
            midpoint = values[lower] * (1 - fraction) + values[Math.ceil(rank)] * fraction;
        }
        const stats = { min, max, percentile: midpoint };
        conditionalStats.set(rule, stats);
        return stats;
    }

    function fractionBetween(number, min, max) {
        const scale = Number.isFinite(max - min) ? 1 : 0.5;
        return (number * scale - min * scale) / (max * scale - min * scale);
    }

    function dataBarLength(rule, number) {
        const { min, max } = conditionalRangeStats(rule);
        const { minLength, maxLength } = rule.dataBar;
        if (min === max) return maxLength;
        return minLength + fractionBetween(number, min, max) * (maxLength - minLength);
    }

    function colorScaleFill(rule, number) {
        const stops = rule.colorScale;
        const midpoint = stops.length === 3 ? stops[1] : undefined;
        const stats = rule.usesRangeValues
            ? conditionalRangeStats(rule, midpoint?.kind === 'percentile' ? midpoint.value : undefined)
            : undefined;
        const thresholds = stops.map(stop => stop.kind === 'num' ? stop.value : stats[stop.kind]);
        if (thresholds.some((value, index) => !Number.isFinite(value) || value < thresholds[index - 1])) return undefined;
        if (midpoint && number === thresholds[1]) return midpoint.color;
        if (number >= thresholds.at(-1)) return stops.at(-1).color;
        if (number <= thresholds[0]) return stops[0].color;
        const upper = midpoint && number > thresholds[1] ? 2 : 1;
        const fraction = fractionBetween(number, thresholds[upper - 1], thresholds[upper]);
        return '#' + stops[upper - 1].rgb.map((start, index) =>
            Math.round(start + fraction * (stops[upper].rgb[index] - start)).toString(16).padStart(2, '0')
        ).join('').toUpperCase();
    }

    function matchesComparison(number, { operator, first, second }) {
        switch (operator) {
            case 'equal': return number === first;
            case 'notEqual': return number !== first;
            case 'lessThan': return number < first;
            case 'lessThanOrEqual': return number <= first;
            case 'greaterThan': return number > first;
            case 'greaterThanOrEqual': return number >= first;
            case 'between': return number >= first && number <= second;
            case 'notBetween': return number < first || number > second;
            default: return false;
        }
    }

    function applyConditionalFormatting(cell, display, row, column) {
        let fill, color, bold, italic, bar;
        const text = !display.numeric && [null, undefined, 'string', 'text'].includes(display.rawType) ? display.raw : '';
        const number = display.numeric ? Number(display.raw) : undefined;
        let comparable;
        for (const rule of currentSheet.conditionalFormats.rules) {
            if (!conditionalRangeContains(rule, row, column)) continue;
            if (rule.dataBar) {
                if (number === undefined) continue;
                bar ??= rule;
            } else if (rule.colorScale) {
                if (number === undefined || fill && !rule.stopIfTrue) continue;
                const scaleFill = colorScaleFill(rule, number);
                if (!scaleFill) continue;
                fill ??= scaleFill;
            } else {
                if (rule.comparison
                    ? number === undefined || !matchesComparison(number, rule.comparison)
                    : !text || (comparable ??= text.toLowerCase()) !== rule.text) continue;
                fill ??= rule.fill;
                color ??= rule.color;
                bold ??= rule.bold;
                italic ??= rule.italic;
            }
            if (rule.stopIfTrue) break;
        }

        const hasStyle = Boolean(fill || color || bold != null || italic != null);
        if (hasStyle || cell.classList.contains('has-conditional-style')) {
            cell.classList.toggle('has-conditional-style', hasStyle);
            cell.classList.toggle('has-conditional-fill', Boolean(fill));
            const properties = {
                '--conditional-fill': fill,
                '--conditional-color': color,
                '--conditional-weight': bold == null ? null : bold ? 'bold' : 'normal',
                '--conditional-italic': italic == null ? null : italic ? 'italic' : 'normal',
            };
            for (const [property, value] of Object.entries(properties)) {
                if (cell.style.getPropertyValue(property) !== (value ?? '')) cell.style.setProperty(property, value ?? '');
            }
        }
        if (bar || cell.classList.contains('has-data-bar')) {
            cell.classList.toggle('has-data-bar', Boolean(bar));
            if (bar) {
                const barColor = bar.dataBar.color;
                const width = dataBarLength(bar, number) + '%';
                if (cell.style.getPropertyValue('--data-bar-color') !== barColor) cell.style.setProperty('--data-bar-color', barColor);
                if (cell.style.getPropertyValue('--data-bar-width') !== width) cell.style.setProperty('--data-bar-width', width);
            } else {
                cell.style.removeProperty('--data-bar-color');
                cell.style.removeProperty('--data-bar-width');
            }
        }
    }

    function includeConditionalRangeCells(addresses, rangeRules) {
        const changed = new Set(addresses);
        const affected = new Set();
        for (const cellAddress of changed) {
            const position = parseAddress(cellAddress);
            if (!position) continue;
            for (const rule of rangeRules) {
                if (conditionalRangeContains(rule, position.row, position.column)) affected.add(rule);
            }
        }
        for (const rule of affected) {
            conditionalStats.delete(rule);
            for (const [row, { cells }] of renderedRows) {
                if (row < rule.top || row > rule.bottom) continue;
                for (const column of cells.keys()) {
                    if (column >= rule.left && column <= rule.right) changed.add(address({ row, column }));
                }
            }
        }
        return changed;
    }

    function refreshVisibleCells(addresses, calculationChanged) {
        const rangeRules = currentSheet?.conditionalFormats?.rangeRules;
        if (calculationChanged) {
            // Offscreen results can change the extrema used by visible conditional formats.
            conditionalStats.clear();
            addresses = new Set(addresses);
            const drafts = pending.get(currentSheet?.name);
            for (const [row, { cells }] of renderedRows) {
                for (const column of cells.keys()) {
                    const key = address({ row, column });
                    const saved = currentSheet.cells.get(key);
                    if (hasFormulaOutput(saved) && !saved.fixedImportedResult || drafts?.get(key)?.formula ||
                        rangeRules?.some(rule => conditionalRangeContains(rule, row, column))) addresses.add(key);
                }
            }
        } else if (rangeRules?.length) addresses = includeConditionalRangeCells(addresses, rangeRules);
        const affectedRows = new Set();
        for (const cellAddress of addresses) {
            const cell = element(cellId(cellAddress));
            if (!cell) continue;
            const row = Number(cell.dataset.row);
            const column = Number(cell.dataset.column);
            if (updateRenderedCell(cell, cellAddress, row, column)) affectedRows.add(row);
        }
        for (const row of affectedRows) paintRowLabels(renderedRows.get(row));
    }

    function updateRenderedCell(cell, cellAddress, row, column) {
        return updateCellContent(cell, cell.firstElementChild, cellAddress, appearanceAt(cellAddress, row, column), row, column);
    }

    function appearanceIdAt({ cells, layout }, cellAddress, row, column) {
        const actual = cells.get(cellAddress);
        return (actual ? actual.appearanceId : layout?.rowAppearances?.[row + 1] ?? layout?.columnAppearances?.[column + 1]) ?? 0;
    }

    function appearanceAt(cellAddress, row, column) {
        const style = currentSheet.layout?.appearances?.[appearanceIdAt(currentSheet, cellAddress, row, column)];
        const format = pending.get(currentSheet.name)?.get(cellAddress)?.format;
        if (!format) return style;
        const original = originalFormat(currentSheet, cellAddress, currentSheet.cells.get(cellAddress));
        if (format === original) return style;
        let preview;
        for (const key of borderProperties) {
            if (!sameFormatValue(format[key], original[key])) {
                preview ??= { ...style };
                preview[key.slice(6).toLowerCase()] = borderCss(format[key]);
            }
        }
        return preview ?? style;
    }

    function borderCss({ style, color }) {
        return Object.hasOwn(borderStrokes, style) ? borderStrokes[style] + ' ' + (color ?? '#000000') : '';
    }

    function decoration(format) {
        return [format.underline && 'underline', format.strike && 'line-through'].filter(Boolean).join(' ');
    }

    function fontFamily(format) {
        const fontName = format.fontName || currentSheet.defaultFormat.fontName;
        if (fontName && !fontFamilies.has(fontName)) {
            const fallback = serifFonts.test(fontName) ? 'serif' : monospaceFonts.test(fontName) ? 'monospace' : 'Carlito, sans-serif';
            fontFamilies.set(fontName, CSS.escape(fontName) + ', ' + fallback);
        }
        return fontFamilies.get(fontName) ?? '';
    }

    function applyTextFormat(cell, label, format, scale = zoom) {
        const { indent } = format;
        const fontSize = format.fontSize || currentSheet.defaultFormat.fontSize;
        cell.style.fontFamily = fontFamily(format);
        cell.style.fontSize = fontSize ? fontSize * scale / 100 + 'pt' : '';
        label.style.textDecorationLine = decoration(format);
        cell.style.textAlign = format.horizontal === 'general' ? '' : format.horizontal;
        cell.dataset.vertical = format.vertical;
        label.classList.toggle('wrap', format.wrap);
        if (indent || cell.style.paddingRight || cell.style.paddingLeft) {
            const right = format.horizontal === 'right';
            cell.style.paddingRight = indent && right ? indent * 3 + 'ch' : '';
            cell.style.paddingLeft = indent && !right ? indent * 3 + 'ch' : '';
        }
    }

    function applyBorders(cell, appearance, previous, format) {
        if (!appearance && !previous) return;
        for (const key of borderProperties) {
            if (previous && sameFormatValue(previous[key], format[key])) continue;
            const stroke = appearance?.[key.slice(6).toLowerCase()];
            if (stroke || previous) cell.style[key] = stroke || '';
        }
    }

    function scheduleRender() {
        if (frame) return;
        frame = requestAnimationFrame(() => {
            frame = 0;
            renderGrid();
            positionCellChoices();
            formulaHelp?.position();
        });
    }

    function reveal({ row, column }, force = false) {
        const merge = mergeAt({ row, column });
        const left = leftOf(column);
        const top = topOf(row);
        const right = leftOf((merge?.right ?? column) + 1);
        const bottom = topOf((merge?.bottom ?? row) + 1);
        if (column >= frozenColumns) {
            const start = left - leftOf(frozenColumns);
            if (start < grid.scrollLeft) grid.scrollLeft = start;
            else if (right > grid.scrollLeft + grid.clientWidth) grid.scrollLeft = Math.min(start, right - grid.clientWidth);
        }
        if (row >= frozenRows) {
            const start = top - topOf(frozenRows);
            if (start < grid.scrollTop) grid.scrollTop = start;
            else if (bottom > grid.scrollTop + grid.clientHeight) grid.scrollTop = Math.min(start, bottom - grid.clientHeight);
        }
        renderGrid(force);
    }

    function* selectedAddresses({ top, bottom, left, right }) {
        for (let row = top; row <= bottom; row++) {
            for (let column = left; column <= right; column++) {
                yield address({ row, column });
            }
        }
    }

    function* populatedPositions(range) {
        const { cells, name } = currentSheet;
        const changes = pending.get(name);
        const { top, bottom, left, right } = range;
        if ((bottom - top + 1) * (right - left + 1) <= cells.size + (changes?.size ?? 0)) {
            for (let row = top; row <= bottom; row++) {
                for (let column = left; column <= right; column++) {
                    const key = address({ row, column });
                    if (cells.has(key) || changes?.has(key)) yield { key, row, column };
                }
            }
            return;
        }
        const pendingKeys = changes?.keys() ?? [];
        for (const keys of [cells.keys(), pendingKeys]) {
            for (const key of keys) {
                if (keys === pendingKeys && cells.has(key)) continue;
                const position = parseAddress(key);
                if (conditionalRangeContains(range, position.row, position.column)) yield { key, ...position };
            }
        }
    }

    function* selectedValues(range) {
        const changes = pending.get(currentSheet.name);
        for (const { key, row } of populatedPositions(range)) {
            if (filterView && !heightOf(row)) continue;
            const cell = currentSheet.cells.get(key);
            yield cell && !hasFormulaOutput(cell) && !changes?.has(key) ? cell.value : cellDisplay(currentSheet, key).raw;
        }
    }

    function updateSummary(range) {
        const { top, bottom, left, right } = range;
        element('summary').textContent = !hasVisibleSelection() || (top === bottom && left === right)
            ? '' : workbookSummary(selectedValues(range));
    }

    function decimalCount(format, key) {
        if (format.numberFormat !== 'general') return format.decimals ?? 2;
        if (!key) return 0;
        const { raw, numeric } = cellDisplay(currentSheet, key);
        if (!numeric) return 0;
        const [mantissa, exponent = 0] = generalNumber(Number(raw), 15).split('E');
        return Math.min(15, Math.max(0, (mantissa.split('.')[1]?.length ?? 0) - Number(exponent)));
    }

    function updateFormatControls(resetBorder = false) {
        const visible = hasVisibleSelection();
        const format = visible ? entryAt(currentSheet, address(active)).format : defaultFormat;
        const selection = { ...format };
        let disabled = !canEditSelection();
        let custom = false;
        let unsupportedCode = false;
        unsupportedSelectionEdges.clear();
        const edge = borderEdge.value;
        let date = false;
        let hasCurrency = false;
        let grouped = Boolean(format.grouped) || format.numberFormat === 'currency';
        let minDecimals = 15;
        let maxDecimals = 0;
        let currency = format.currency ?? 'USD';
        let hasFill = false;
        function observe(entry, key) {
            custom ||= entry.numberFormat === 'custom';
            unsupportedCode ||= unsupportedNumberFormat(entry);
            if (selection.numberCode !== entry.numberCode) selection.numberCode = mixedFormat;
            date ||= entry.numberFormat === 'date';
            hasCurrency ||= entry.numberFormat === 'currency';
            if (grouped !== (Boolean(entry.grouped) || entry.numberFormat === 'currency')) grouped = mixedFormat;
            if (currency !== (entry.currency ?? 'USD')) currency = mixedFormat;
            // Once two precisions differ, neither limit applies to the whole selection.
            if (!disabled && !custom && !date && minDecimals >= maxDecimals) {
                const digits = decimalCount(entry, key);
                minDecimals = Math.min(minDecimals, digits);
                maxDecimals = Math.max(maxDecimals, digits);
            }
            hasFill ||= entry.fill !== 'none';
            for (const property of formatProperties) {
                if (entry[property] === unsupportedBorder) unsupportedSelectionEdges.add(property);
                if (!sameFormatValue(selection[property], entry[property])) selection[property] = mixedFormat;
            }
        }
        if (visible) {
            const range = bounds();
            const { top, bottom, left, right } = range;
            const { cells, rowFormats, columnFormats } = currentSheet;
            const countsByRow = new Map();
            const countsByColumn = new Uint32Array(right - left + 1);
            disabled ||= containsValidation(range);
            let populated = 0;
            for (const { key, row, column } of populatedPositions(range)) {
                observe(entryAt(currentSheet, key).format, key);
                disabled ||= readOnlyCell(currentSheet, key) || Boolean(validationAt(currentSheet, key));
                populated++;
                if (rowFormats.has(row)) countsByRow.set(row, (countsByRow.get(row) ?? 0) + 1);
                else countsByColumn[column - left]++;
            }
            let rowsWithColumnFormats = bottom - top + 1;
            for (const [row, format] of rowFormats) {
                if (row < top || row > bottom) continue;
                rowsWithColumnFormats--;
                if ((countsByRow.get(row) ?? 0) < countsByColumn.length) observe(format);
            }
            for (let column = left; column <= right; column++) {
                if (countsByColumn[column - left] < rowsWithColumnFormats)
                    observe(columnFormats.get(column) ?? currentSheet.defaultFormat);
            }
            disabled ||= currentSheet.readOnlyRows.some(restricted => {
                const intersection = { top: Math.max(top, restricted.top), bottom: Math.min(bottom, restricted.bottom),
                    left: Math.max(left, restricted.left), right: Math.min(right, restricted.right) };
                if (intersection.top > intersection.bottom || intersection.left > intersection.right) return false;
                if ((intersection.bottom - intersection.top + 1) * (intersection.right - intersection.left + 1) > populated)
                    return true;
                for (const key of selectedAddresses(intersection)) if (!cells.has(key)) return true;
                return false;
            });
        }

        formatToolsButton.disabled = disabled;
        for (const [property, button] of Object.entries(formatToggles)) {
            button.disabled = disabled;
            button.setAttribute('aria-pressed', selection[property] === mixedFormat ? 'mixed' : selection[property]);
        }
        for (const [property, select] of Object.entries(alignments)) {
            select.disabled = disabled;
            select.value = selection[property] === mixedFormat ? 'mixed' : selection[property];
        }
        for (const [property, input] of Object.entries(fontInputs)) {
            const mixed = selection[property] === mixedFormat;
            input.disabled = resetFontButtons[property].disabled = disabled;
            fontMenus[property].disabled = disabled || !window.CellBridgeMenu;
            input.placeholder = mixed ? 'Mixed' : 'Default';
            input.title = input.getAttribute('aria-label') + ': ' + (mixed ? 'Mixed' : selection[property] || 'Default');
            if (document.activeElement !== input || !input.dataset.editing) input.value = mixed ? '' : selection[property] || '';
        }
        noFillButton.disabled = disabled || !hasFill;
        const mixedCode = selection.numberFormat === mixedFormat || selection.numberCode === mixedFormat;
        const help = unsupportedCode ? customFormatHelp : customCodeHelp;
        numberFormat.value = mixedCode ? 'mixed' : selection.numberFormat;
        numberFormat.disabled = disabled || unsupportedCode;
        numberFormat.title = custom ? help : 'Number format';
        numberFormat.setAttribute('aria-label', unsupportedCode ? 'Number format. ' + help : 'Number format');
        numberCodeInput.disabled = element('apply-number-code').disabled = numberFormat.disabled;
        numberCodeInput.title = unsupportedCode ? help : 'Custom number code';
        indentInput.disabled = element('apply-indent').disabled = disabled;
        borderEdge.disabled = disabled;
        const unsupportedEdge = unsupportedSelectionEdges.has(edge);
        borderStyle.disabled = disabled || unsupportedEdge;
        const resetFields = formatPanel.hidden || !formatPanel.contains(document.activeElement);
        if (resetFields) {
            formatError.hidden = true;
            numberCodeInput.value = mixedCode ? '' : selection.numberCode ?? '';
            numberCodeInput.placeholder = unsupportedCode ? 'Read only in Sheets' : mixedCode ? 'Mixed' : '0.00" kg"';
            indentInput.value = selection.indent === mixedFormat ? '' : selection.indent;
            indentInput.placeholder = selection.indent === mixedFormat ? 'Mixed' : '';
        }
        if (resetFields || resetBorder) {
            const stroke = selection[edge];
            borderStyle.value = unsupportedEdge ? 'unsupported' : stroke === mixedFormat ? 'mixed' : stroke.style;
            borderColor.value = stroke.color ?? '#000000';
        }
        updateBorderActions();
        const code = selection.numberFormat === 'currency' ? (currency === mixedFormat ? 'Mixed' : currency) : '$';
        const currencyCode = element('currency-code');
        if (currencyCode.textContent !== code) currencyCode.textContent = code;
        currencyButton.title = unsupportedCode ? help : code === '$' ? 'Choose currency' : 'Choose currency: ' + code;
        currencyButton.disabled = numberFormat.disabled || !window.CellBridgeMenu;
        groupDigits.disabled = numberFormat.disabled || custom || date || hasCurrency;
        groupDigits.setAttribute('aria-pressed', grouped === mixedFormat ? 'mixed' : String(grouped));
        groupDigits.title = custom ? help : date ? 'Choose Number to use a thousands separator.'
            : hasCurrency ? 'Currency includes a thousands separator.' : 'Thousands separator';
        increaseDecimal.disabled = numberFormat.disabled || custom || date || minDecimals === 15;
        decreaseDecimal.disabled = numberFormat.disabled || custom || date || maxDecimals === 0;
        const detail = minDecimals === maxDecimals ? 'Current decimal places: ' + minDecimals : 'Mixed decimal places';
        for (const button of [increaseDecimal, decreaseDecimal]) {
            button.title = custom ? help : date ? 'Choose a number format to change decimal places.'
                : button.getAttribute('aria-label') + (disabled ? '' : '. ' + detail);
        }
        for (const { property, label, fallback, wrapper, button, input } of colorTools) {
            const selected = selection[property] === mixedFormat ? 'mixed' : selection[property];
            const swatch = hexColor.test(format[property]) ? format[property] : fallback;
            const state = selected === 'mixed' ? 'Mixed ' + label + 's. '
                : selected === 'none' ? 'No fill. ' : selected === 'unsupported' ? 'Unsupported fill. ' : '';
            input.disabled = button.disabled = disabled;
            input.value = swatch;
            input.setAttribute('aria-label', state + 'Choose ' + label);
            input.parentElement.title = state + 'Choose ' + label;
            button.title = state + 'Apply ' + label + ' ' + swatch;
            button.setAttribute('aria-label', button.title);
            wrapper.dataset.state = hexColor.test(selected) ? 'color' : selected;
            wrapper.style.setProperty('--swatch', swatch);
        }
    }

    function updateSelectionDetails() {
        updateFormatControls();
        updateSummary(bounds());
    }

    function updateValueBar() {
        if (!dragging) updateSelectionDetails();
        updateCalculationStatus();
        if (!currentSheet) return;
        const range = bounds();
        const { top, bottom, left, right } = range;
        const first = address({ row: top, column: left });
        const last = address({ row: bottom, column: right });
        const browsing = edit && edit.sheet !== currentSheet.name;
        const cellAddress = browsing ? edit.address : address(active);
        const visible = hasVisibleSelection();
        const worksheet = browsing ? editWorksheet() : currentSheet;
        const entry = browsing ? edit.original : visible ? entryAt(worksheet, cellAddress) : { value: '', formula: false };
        const readOnly = (!browsing && !visible) || !worksheet || readOnlyCell(worksheet, cellAddress);
        const header = !browsing && visible && canEditHeader(cellAddress);
        fillHandle.hidden = readOnly || Boolean(edit || mergeAt(active) || mergeAt(end));
        fillHandle.classList.toggle('beside-filter', Boolean(hasFilterArrow(bottom, right)));
        const validation = readOnly ? undefined : validationAt(worksheet, cellAddress);
        if (document.activeElement !== nameBox) nameBox.value = first === last ? first : first + ':' + last;
        if (edit?.input !== valueBar) valueBar.value = edit?.input.value ?? entry.value;
        valueBar.setAttribute('aria-label', header ? 'Table header for ' + cellAddress
            : browsing ? 'Formula for ' + edit.sheet + '!' + cellAddress
            : visible ? 'Formula or value for ' + cellAddress : 'Formula or value');
        valueBar.readOnly = applyingStructure || edit?.input === editor || readOnly && !header;
        valueBar.inputMode = validationInputMode(validation);
        const cellState = element('cell-state');
        cellState.textContent = browsing ? 'Editing ' + edit.sheet + '!' + cellAddress
            : !visible ? 'No visible cell selected.'
            : header ? 'Table header'
            : worksheet.internalLinks.has(cellAddress) ? 'Worksheet link · Enter to follow · ' + linkShortcut().label
            : worksheet.links.has(cellAddress) ? 'Web link · ' + linkShortcut().label : readOnly ? 'Read-only cell'
            : validation ? validation.prompt ?? validationInstruction(validation)
            : (edit?.formula ?? entry.formula) ? 'Formula' : '';
        if (validation && !validationAcceptsEntry(validation, originalEntry(currentSheet, cellAddress))) {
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

    const validationOperators = {
        between: 'Between', notBetween: 'Not between',
        equal: 'Equal to', notEqual: 'Not equal to',
        lessThan: 'Less than', lessThanOrEqual: 'Less than or equal to',
        greaterThan: 'Greater than', greaterThanOrEqual: 'Greater than or equal to'
    };
    for (const [value, label] of Object.entries(validationOperators)) {
        validationOperator.add(new Option(label, value));
        element('rule-operator').add(new Option(label, value));
    }

    function twoValidationBounds(operator) {
        return operator === 'between' || operator === 'notBetween';
    }

    function validationInputMode(rule) {
        if (!rule || rule.choices || !['between', 'equal', 'greaterThan', 'greaterThanOrEqual'].includes(rule.operator ?? 'between') ||
            Number(rule.formula1 ?? rule.minimum) < 0) return 'text';
        return rule.decimal || rule.type === 'decimal' ? 'decimal' : 'numeric';
    }

    function validationInstruction(rule) {
        if (rule.choices) return 'Choose a value from the list.';
        const operator = rule.operator ?? 'between';
        const condition = validationOperators[operator].toLowerCase() + ' ' + (rule.formula1 ?? rule.minimum) +
            (twoValidationBounds(operator) ? ' and ' + (rule.formula2 ?? rule.maximum) : '');
        return 'Enter a ' + (rule.decimal || rule.type === 'decimal' ? 'number' : 'whole number') + ' ' + condition + '.';
    }

    function matchingChoice(rule, { value, numeric }) {
        if (!numeric) return rule.choices.includes(value) ? value : undefined;
        if (rule.literalList)
            return rule.choices.find(choice => isEditedNumber(choice) && Number(choice) === Number(value));
    }

    function validationAcceptsEntry(rule, entry) {
        const { value, formula, numeric } = entry;
        if (formula) return false;
        if (isBlankEntry(entry)) return rule.allowBlank;
        if (rule.choices) return matchingChoice(rule, entry) !== undefined;
        const number = Number(value);
        return numeric && (rule.decimal || rule.type === 'decimal' || Number.isInteger(number)) && matchesComparison(number, {
            operator: rule.operator ?? 'between', first: Number(rule.formula1 ?? rule.minimum),
            second: Number(rule.formula2 ?? rule.maximum)
        });
    }

    function updateCellChoices(validation, cellAddress, entry) {
        const rule = edit ? undefined : validation?.choices && validation;
        cellChoices.hidden = !rule;
        if (!rule) return;
        if (displayedChoices !== rule) {
            const options = rule.choices.map(choice => new Option(choice, choice));
            if (rule.allowBlank) options.unshift(new Option('Clear cell', ''));
            cellChoices.replaceChildren(...options);
            displayedChoices = rule;
        }
        const choice = isBlankEntry(entry) && rule.allowBlank ? '' : matchingChoice(rule, entry);
        if (choice === undefined) cellChoices.selectedIndex = -1;
        else cellChoices.value = choice;
        cellChoices.setAttribute('aria-label', 'Choose value for ' + cellAddress);
        positionCellChoices();
    }

    function positionCellChoices() {
        if (cellChoices.hidden) return;
        const { x, y } = projectBox(activeBox(), grid);
        const left = x.start;
        const right = left + x.size;
        const top = y.start;
        const bottom = top + y.size;
        const viewLeft = grid.scrollLeft + (active.column < frozenColumns ? headerWidth : leftOf(frozenColumns));
        const viewRight = grid.scrollLeft + grid.clientWidth;
        const viewTop = grid.scrollTop + (active.row < frozenRows ? headingHeight : topOf(frozenRows));
        const viewBottom = grid.scrollTop + grid.clientHeight;
        const width = cellChoices.offsetWidth;
        const height = cellChoices.offsetHeight;
        const visible = left < viewRight && right > viewLeft && top < viewBottom && bottom > viewTop &&
            viewRight - viewLeft >= width && viewBottom - viewTop >= height;
        cellChoices.style.visibility = visible ? '' : 'hidden';
        if (!visible) return;

        const beside = right + width <= viewRight ? right : left - width >= viewLeft ? left - width : right - width;
        cellChoices.style.left = Math.max(viewLeft, Math.min(beside, viewRight - width)) + 'px';
        cellChoices.style.top = Math.max(viewTop, Math.min(top, viewBottom - height)) + 'px';
    }

    cellChoices.addEventListener('change', () => {
        setNotice();
        if (!record([{ address: address(active), entry: { value: cellChoices.value, formula: false } }])) updateValueBar();
        grid.focus({ preventScroll: true });
    });

    function updateNotice() {
        const blockedCell = submittedUndoCell(undo.at(-1));
        const invalid = pendingCalculation?.rejected;
        const issue = invalid && window.CellBridgeWorkbookFormulas?.syntaxIssue?.(invalid.value);
        const guidance = invalid && ('Can’t save yet. ' + invalid.sheet + '!' + invalid.address + ' ' +
            (issue || 'has an invalid or unsupported formula') + '. Your edits are still in this tab.');
        const message = session.recoveryMessage || notice || guidance || saveError ||
            (blockedCell ? 'Undo for ' + blockedCell + ' is unavailable while its edit is saving.' : '');
        element('notice').hidden = !message;
        element('notice').toggleAttribute('data-error', Boolean(session.recoveryMessage || guidance || saveError));
        const text = element('notice-text');
        if (text.textContent !== message) text.textContent = message;
        retry.hidden = !loadFailed;
        fixFormula.hidden = !invalid || message !== guidance;
        if (invalid) fixFormula.textContent = 'Edit ' + invalid.address;
    }

    fixFormula.addEventListener('click', () => {
        const invalid = pendingCalculation?.rejected;
        if (!invalid || !finishEdit()) return;
        const position = parseAddress(invalid.address);
        if (!position || !switchSheet(invalid.sheet)) return;
        if (filterView && !positionVisible(position)) clearFilter();
        select(position);
        valueBar.focus({ preventScroll: true });
        valueBar.setSelectionRange(valueBar.value.length, valueBar.value.length);
    });

    function setNotice(message = '') {
        notice = message;
        updateNotice();
    }

    function editChanged() {
        return Boolean(edit && !sameValue(draftEntry(), edit.original));
    }

    function dirty() {
        return Boolean(submittedChanges) || postingStructure || pending.size > 0 || dimensions.size > 0 || editChanged();
    }

    function updateControls() {
        refreshPanelTarget();
        const changed = dirty();
        const canEdit = Boolean(workbook?.canEdit);
        saveButton.disabled = applyingStructure || !changed || !canEdit || conflictRequiresReload ||
            Boolean(session.recoveryMessage || session.saveBlock);
        updateWorksheetActions();
        updateSheetActions();
        grid.toggleAttribute('data-editing-cell', Boolean(edit));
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
        findButton.disabled = !currentSheet;
        updateSaveStatus(changed);
    }

    function updateSaveStatus(changed = dirty()) {
        const [state, label] = submittedChanges || postingStructure ? ['saving', 'Saving…']
            : loadFailed ? ['error', 'Load failed']
            : !workbook ? ['loading', 'Loading workbook…']
            : session.recoveryMessage || conflictRequiresReload ? ['error', 'Reload required']
            : session.saveBlock && (workbook.canEdit || changed) ? ['error', 'Save blocked']
            : !workbook.canEdit ? ['read-only', 'View only']
            : pendingCalculation?.rejected ? ['error', 'Fix formula']
            : saveError && changed ? ['error', 'Save failed']
            : changed ? ['unsaved', 'Unsaved changes']
            : session.draftDirty && !applyingStructure ? ['dirty', 'Draft']
            : readOnlySheet(currentSheet) ? ['read-only', 'View only']
            : ['saved', lastSaveAutomatic ? 'Autosaved' : 'Saved'];
        if (status.dataset.state !== state || status.textContent !== label) {
            status.dataset.state = state;
            status.textContent = label;
        }
    }

    function select(position, extend = false, scroll = true) {
        position = anchorAt(position);
        if (!cellVisible(position)) return;
        if (selectedChart) selectChart();
        end = position;
        if (!extend || !hasVisibleSelection()) active = position;
        showSelection(scroll ? position : null);
    }

    function showSelection(position) {
        formulaHelp?.closePanel();
        refreshPanelTarget();
        pasteTextTarget = undefined;
        closeWorksheetContextMenu();
        cancelFillDrag();
        setExtending(false);
        if (position) reveal(position);
        renderSelection();
        updateActiveDescendant();
        updateValueBar();
    }

    function revealCurrentTab() {
        const currentTab = tabs.querySelector('[aria-pressed="true"]');
        if (!currentTab) return;
        const strip = tabs.getBoundingClientRect();
        const tab = currentTab.getBoundingClientRect();
        if (tab.left < strip.left) tabs.scrollLeft += tab.left - strip.left;
        else if (tab.right > strip.right) tabs.scrollLeft += tab.right - strip.right;
    }

    function tabFor(name) {
        return [...tabs.children].find(button => button.textContent === name);
    }

    function renderTabs() {
        const names = workbook.sheets.map(worksheet => worksheet.name);
        const buttons = Array.from(tabs.children);
        if (buttons.length !== names.length || buttons.some((button, index) => button.textContent !== names[index])) {
            tabs.replaceChildren(...names.map(name => {
                const button = document.createElement('button');
                button.type = 'button';
                button.textContent = name;
                button.title = name;
                button.addEventListener('pointerdown', event => {
                    if (event.button === 0 && formulaOperand()) event.preventDefault();
                });
                button.addEventListener('click', () => switchSheet(name, true));
                button.addEventListener('dblclick', () => openSheetName(name, button));
                button.addEventListener('contextmenu', event => openSheetMenu(name, button, event));
                button.addEventListener('keydown', event => {
                    if (isContextMenuKey(event)) openSheetMenu(name, button, event);
                    else if (event.key === 'F2' && !event.isComposing && canManageSheet(name)) {
                        event.preventDefault();
                        openSheetName(name, button);
                    }
                });
                return button;
            }));
            sheetPicker.replaceChildren(...names.map(name => new Option(name, name)));
        }
        sheetPicker.parentElement.hidden = names.length < 2;
        sheetPicker.value = currentSheet?.name ?? '';
        for (const button of tabs.children) {
            button.setAttribute('aria-pressed', button.textContent === currentSheet?.name);
            button.setAttribute('aria-keyshortcuts', 'F2 Shift+F10 ContextMenu');
        }
        revealCurrentTab();
    }

    function canWriteSheets() {
        return workbook?.canWrite === true && workbook.canEdit && !peerRefreshPending &&
            !conflictRequiresReload && !session.recoveryMessage;
    }

    function writableSheet(name) {
        const worksheet = workbook?.sheets.find(sheet => sheet.name === name);
        return worksheet && !worksheet.readOnly;
    }

    function canManageSheet(name) {
        return canWriteSheets() && worksheetActionAvailable() && writableSheet(name);
    }

    function updateSheetActions() {
        addSheetButton.disabled = !sheetNameForm.hidden || !canManageSheet(currentSheet?.name);
        sheetMenuButton.disabled = addSheetButton.disabled || !window.CellBridgeMenu;
        if (sheetMenuButton.disabled && sheetMenuButton.getAttribute('aria-expanded') === 'true') {
            window.CellBridgeMenu?.close();
        }
        sheetNameInput.readOnly = applyingStructure;
        sheetNameApply.disabled = !canManageSheet(sheetNameTarget?.name);
        sheetNameCancel.disabled = applyingStructure;
    }

    function openSheetMenu(name, anchor, event) {
        if (!sheetNameForm.hidden || !canManageSheet(name) || !window.CellBridgeMenu || !finishEdit()) return;
        if (anchor === sheetMenuButton && anchor.getAttribute('aria-expanded') === 'true') {
            window.CellBridgeMenu.close(true);
            return;
        }
        window.CellBridgeMenu.open({
            anchor, event, label: 'Actions for ' + name,
            items: sheetActions(name, anchor),
            onClose: () => sheetMenuButton.setAttribute('aria-expanded', 'false')
        });
        if (anchor === sheetMenuButton && window.CellBridgeMenu.isOpen) anchor.setAttribute('aria-expanded', 'true');
    }

    function sheetActions(name, anchor) {
        const index = workbook.sheets.findIndex(sheet => sheet.name === name);
        const canDelete = workbook.sheets.length > 1;
        const move = (direction, disabled, reason) => ({
            id: 'moveSheet-' + direction, label: 'Move ' + direction, direction, disabled,
            title: disabled ? reason : undefined,
            run() {
                if (activateSheetCommandTarget(name)) void runStructure({ kind: 'moveSheet', sheet: name, range: 'A1', type: direction });
            }
        });
        return [
            { id: 'renameSheet', label: 'Rename worksheet', run: () => openSheetName(name, anchor) },
            { id: 'duplicateSheet', label: 'Duplicate worksheet', run: () => duplicateSheet(name) },
            move('left', index <= 0, 'Already the first worksheet.'),
            move('right', index >= workbook.sheets.length - 1, 'Already the last worksheet.'),
            null,
            { id: 'deleteSheet', label: 'Delete worksheet', destructive: true, disabled: !canDelete,
                title: canDelete ? undefined : 'Keep at least one visible worksheet.',
                run: () => {
                    if (workbook.sheets.length < 2 || !activateSheetCommandTarget(name)) return;
                    openStructure('deleteSheet', selectionTarget(), { anchor });
                } }
        ];
    }

    function duplicateSheet(sheet) {
        if (!activateSheetCommandTarget(sheet)) return;
        const names = new Set(workbook.sheets.map(tab => tab.name.toLowerCase()));
        for (let index = 2; ; index++) {
            const suffix = ' (' + index + ')';
            const stem = sheet.slice(0, 31 - suffix.length).replace(/[\uD800-\uDBFF]$/, '').trimEnd();
            const name = stem + suffix;
            if (!names.has(name.toLowerCase())) {
                void runStructure({ kind: 'duplicateSheet', sheet, range: 'A1', name });
                return;
            }
        }
    }

    function openSheetName(name, anchor, { kind = 'renameSheet', value = name, message = '' } = {}) {
        if (!canManageSheet(name) || !finishEdit()) return;
        sheetNameTarget = { name, anchor, kind };
        sheetNameLabel.textContent = kind === 'renameSheet' ? 'Rename worksheet' : 'Name the new worksheet';
        sheetNameApply.textContent = kind === 'addSheet' ? 'Add' : kind === 'duplicateSheet' ? 'Duplicate' : 'Rename';
        sheetNameInput.value = value;
        sheetNameInput.removeAttribute('aria-invalid');
        sheetNameMessage.textContent = message;
        sheetNameForm.hidden = false;
        updateSheetActions();
        sheetNameInput.focus({ preventScroll: true });
        sheetNameInput.select();
    }

    function closeSheetName(restoreFocus = false) {
        const target = sheetNameTarget;
        sheetNameTarget = undefined;
        sheetNameForm.hidden = true;
        updateSheetActions();
        if (restoreFocus) (target?.anchor.isConnected ? target.anchor : tabFor(target?.name))?.focus({ preventScroll: true });
    }

    function activateSheetCommandTarget(name) {
        return canManageSheet(name) && finishEdit() && (currentSheet.name === name || switchToSheet(name));
    }

    function sheetNameError(name, originalName) {
        if (!name || name.length > 31) return 'Enter a worksheet name with 1 to 31 characters.';
        if (/[:\\/?*\[\]]|\p{Cc}/u.test(name) || name.startsWith("'") || name.endsWith("'")) {
            return 'Names cannot contain : \\ / ? * [ ] or start or end with an apostrophe.';
        }
        if (/^History$/i.test(name)) return 'Excel reserves History as a worksheet name.';
        if (workbook.sheets.some(sheet => sheet.name !== originalName && sheet.name.toLowerCase() === name.toLowerCase())) {
            return 'A worksheet already has that name.';
        }
    }

    addSheetButton.addEventListener('click', () => {
        const sheet = currentSheet?.name;
        if (!activateSheetCommandTarget(sheet)) return;
        let index = 1;
        while (sheetNameError('Sheet' + index)) index++;
        void runStructure({ kind: 'addSheet', sheet, range: 'A1', name: 'Sheet' + index });
    });
    sheetMenuButton.addEventListener('click', () => openSheetMenu(currentSheet?.name, sheetMenuButton));
    sheetNameCancel.addEventListener('click', () => closeSheetName(true));
    sheetNameForm.addEventListener('keydown', event => {
        if (event.key === 'Escape' && !event.isComposing && !applyingStructure) {
            event.preventDefault();
            closeSheetName(true);
        }
    });
    sheetNameInput.addEventListener('input', () => {
        sheetNameInput.removeAttribute('aria-invalid');
        sheetNameMessage.textContent = '';
    });
    sheetNameForm.addEventListener('submit', event => {
        event.preventDefault();
        const sheet = sheetNameTarget?.name;
        if (!canManageSheet(sheet)) return;
        const { kind } = sheetNameTarget;
        const name = sheetNameInput.value.trim();
        const error = sheetNameError(name, kind === 'renameSheet' ? sheet : undefined);
        if (error) {
            sheetNameInput.setAttribute('aria-invalid', 'true');
            sheetNameMessage.textContent = error;
            sheetNameInput.focus({ preventScroll: true });
        } else if (kind === 'renameSheet' && name === sheet) {
            closeSheetName(true);
        } else if (activateSheetCommandTarget(sheet)) {
            void runStructure({ kind, sheet, range: 'A1', name }, { nameForm: true });
        }
    });

    function refreshSheet() {
        formulaHelp?.closePanel();
        functionButton.disabled = !currentSheet || !formulaHelp;
        pasteTextTarget = undefined;
        closeWorksheetContextMenu();
        cancelFillDrag();
        conditionalStats.clear();
        dragging = false;
        pressedLink = undefined;
        setExtending(false);
        grid.hidden = !currentSheet;
        placeholder.hidden = Boolean(currentSheet);
        placeholder.textContent = 'This workbook has no worksheets in the supported range.';
        valueBar.disabled = nameBox.disabled = extendButton.disabled = element('expand-formula').disabled = !currentSheet;
        if (!currentSheet) {
            fillRight.disabled = fillDown.disabled = autoSumButton.disabled = sortAscending.disabled = sortDescending.disabled = true;
            nameBox.value = valueBar.value = element('summary').textContent = element('cell-state').textContent = '';
            findBar.hidden = true;
            findButton.setAttribute('aria-expanded', 'false');
        }
        grid.setAttribute('aria-label', currentSheet ? 'Worksheet ' + currentSheet.name : 'Worksheet');
        grid.setAttribute('aria-readonly', readOnlySheet(currentSheet));
        const toolHelp = currentSheet && readOnlySheet(currentSheet) ? 'This sheet is view only.' : '';
        workbookToolHelp.hidden = !toolHelp;
        workbookToolHelp.textContent = toolHelp;
        sizeSheet();
        const previous = active;
        if (currentSheet) reconcileSelection();
        indexMatches();
        renderTabs();
        renderSelection(true);
        if (active !== previous && hasVisibleSelection()) reveal(active, true);
        else renderGrid(true);
        updateValueBar();
        updateFormulaHelp();
    }

    function switchSheet(name, canPick = false) {
        if (applyingStructure || worksheetDialogOpen()) return false;
        if (currentSheet?.name === name) return true;
        if (!workbook.sheets.some(worksheet => worksheet.name === name)) return false;
        if (canPick && formulaOperand()) {
            switchReferenceSheet(name);
            return true;
        }
        if (!finishEdit()) return false;
        if (!sheetNameForm.hidden) closeSheetName();
        return switchToSheet(name);
    }

    function switchToSheet(name, view) {
        const nextSheet = workbook.sheets.find(worksheet => worksheet.name === name);
        if (!nextSheet) return false;
        filterView = undefined;
        selectedChart = undefined;
        currentSheet = nextSheet;
        active = view?.active ?? { row: 0, column: 0 };
        end = view?.end ?? active;
        grid.scrollTo(view?.left ?? 0, view?.top ?? 0);
        setNotice();
        refreshSheet();
        updateControls();
        return true;
    }

    sheetPicker.addEventListener('change', () => {
        if (!switchSheet(sheetPicker.value, true)) sheetPicker.value = currentSheet?.name ?? '';
    });
    document.addEventListener('pointerdown', event => {
        openingReferencePicker = event.target === sheetPicker && isFormulaSheetControl(sheetPicker);
    }, { capture: true });
    for (const target of [tabs, sheetPicker]) {
        target.addEventListener('focusout', event => {
            const next = event.relatedTarget;
            if (edit && next !== edit.input && !isFormulaSheetControl(next) && !inWorksheetTools(next)) finishEdit();
        });
    }
    new ResizeObserver(revealCurrentTab).observe(tabs);

    function followInternalLink(link) {
        if (!finishEdit() || !switchSheet(link.targetSheet)) return;
        leaveGrid = false;
        select(link.target);
        grid.focus({ preventScroll: true });
    }

    function cellChange(worksheet, cellAddress, entry, original) {
        const formatOnly = sameValue(entry, original);
        const format = formatDifference(original.format, entry.format);
        // A pending preset can be copied to another cell before it has a native format ID.
        // Preserve the source grouping even if the destination currently uses the opposite.
        if (format && ['number', 'percent'].includes(format.numberFormat) && format.numberFormatId == null &&
            (format.grouped || original.format.grouped)) format.grouped = Boolean(format.grouped);
        else if (format) delete format.grouped;
        const change = { sheet: worksheet.name, address: cellAddress, value: formatOnly ? '' : entry.value };
        if (format && Object.keys(format).length) change.format = format;
        if (formatOnly) {
            if (!change.format) return;
            change.formatOnly = true;
        } else if (entry.formula) change.formula = true;
        else if (entry.literalType === 'number' && (!isEditedNumber(entry.value) || !hasCanonicalNumberSpelling(entry.value) ||
            original.numeric && Number(original.value) === Number(entry.value)))
            change.literalType = 'number';
        else if (!entry.numeric && (entry.literalType === 'string' || inputIsNumber(worksheet, cellAddress, entry.value)))
            change.literalType = 'string';
        return change;
    }

    function cellChanges(changedSheets, base) {
        const changes = [];
        for (const [sheetName, cells] of changedSheets) {
            const worksheet = base.sheets.find(sheet => sheet.name === sheetName);
            for (const [cellAddress, entry] of cells) {
                const change = cellChange(worksheet, cellAddress, entry, originalEntry(worksheet, cellAddress));
                if (change) changes.push(change);
            }
        }
        return changes;
    }

    function preSaveEntry(worksheet, cellAddress, submitted) {
        let entries = preSaveEntries.get(worksheet);
        if (!entries) preSaveEntries.set(worksheet, entries = new WeakMap());
        let entry = entries.get(submitted);
        if (!entry) {
            entry = originalEntry(worksheet, cellAddress);
            entries.set(submitted, entry);
        }
        return entry;
    }

    function changesAfterSave(latest, savedWorkbook) {
        const remaining = new Map(latest);
        for (const [sheetName, submittedCells] of submittedChanges) {
            const originalSheet = workbook.sheets.find(worksheet => worksheet.name === sheetName);
            const savedSheet = savedWorkbook?.sheets.find(worksheet => worksheet.name === sheetName);
            const cells = new Map(remaining.get(sheetName));
            for (const [cellAddress, submitted] of submittedCells) {
                // A missing entry can be an undo to the state before this save.
                const desired = cells.get(cellAddress) ?? preSaveEntry(originalSheet, cellAddress, submitted);
                const saved = savedSheet ? originalEntry(savedSheet, cellAddress) : submitted;
                const rebased = savedSheet ? applyEntryDifference(submitted, desired, saved) : desired;
                if (sameEntry(rebased, saved)) cells.delete(cellAddress);
                else cells.set(cellAddress, rebased);
            }
            if (cells.size) remaining.set(sheetName, cells);
            else remaining.delete(sheetName);
        }
        return remaining;
    }

    function acknowledgeFormats(savedWorkbook) {
        const acknowledged = new Map();
        for (const { sheet, address, format } of cellChanges(submittedChanges, workbook)) {
            const preset = format?.numberFormat && format.numberFormat !== 'general' && format.numberFormatId === undefined;
            if (!preset && format?.fontName !== '' && format?.fontSize !== 0) continue;
            const worksheet = savedWorkbook.sheets.find(worksheet => worksheet.name === sheet);
            if (!worksheet) continue;
            const saved = originalEntry(worksheet, address).format;
            if (!acknowledged.has(sheet)) acknowledged.set(sheet, new Map());
            acknowledged.get(sheet).set(address, { saved, submitted: format, preset });
        }
        if (!acknowledged.size) return;

        // A structural command separates different cell coordinates and format IDs.
        for (const history of [undo, redo]) for (let i = history.length - 1; i >= 0; i--) {
            const transaction = history[i];
            if (transaction.restore) break;
            const cells = acknowledged.get(transaction.sheet);
            if (!cells) continue;
            for (const change of transaction.changes) {
                const resolved = cells.get(change.address);
                if (!resolved) continue;
                // The server returns the assigned number format ID and inherited font
                // values. Returning to this point in history must leave the sheet clean.
                const { saved, submitted, preset } = resolved;
                for (const key of ['previous', 'entry']) {
                    const snapshot = change[key];
                    const { format } = snapshot;
                    const next = { ...format };
                    // A single-section custom code can be returned as the matching built-in preset.
                    if (preset && (sameNumberPreset(saved, submitted) || submitted.numberFormat === 'custom' &&
                        ['number', 'percent'].includes(saved.numberFormat)) &&
                        sameNumberPreset(format, submitted) && format.numberFormatId === undefined) {
                        next.numberFormat = saved.numberFormat;
                        for (const reference of formatReferences.numberFormat) next[reference] = saved[reference];
                    }
                    if (submitted.fontName === '' && format.fontName === '') next.fontName = saved.fontName;
                    if (submitted.fontSize === 0 && format.fontSize === 0) next.fontSize = saved.fontSize;
                    change[key] = { ...snapshot, format: next };
                }
            }
        }
    }

    function cellChangeSize(worksheet, cellAddress, entry, submitted) {
        // An entry belongs to one cell. Its patch can differ between workbook revisions and the submitted batch.
        const baseline = submitted ?? worksheet;
        let sizes = cellChangeSizes.get(baseline);
        if (!sizes) cellChangeSizes.set(baseline, sizes = new WeakMap());
        let size = sizes.get(entry);
        if (size === undefined) {
            const change = cellChange(worksheet, cellAddress, entry, submitted ?? originalEntry(worksheet, cellAddress));
            size = change ? requestEncoder.encode(JSON.stringify(change)).length : 0;
            sizes.set(entry, size);
        }
        return size;
    }

    function fitsSaveRequest(changes, base = workbook, baseChanges, sizes = dimensions) {
        let changeCount = 0;
        for (const cells of changes.values()) changeCount += cells.size;
        if (changeCount > changeLimit || sizes.size > changeLimit) return false;
        let bytes = requestEnvelopeSizes.get(base);
        if (bytes === undefined) {
            bytes = requestEncoder.encode(JSON.stringify({ version: base.version, changes: [], history: base.history ?? undefined })).length;
            requestEnvelopeSizes.set(base, bytes);
        }
        if (sizes.size) bytes += requestEncoder.encode(JSON.stringify({ dimensions: [...sizes.values()] })).length - 1;
        let separator = 0;
        for (const [name, cells] of changes) {
            const worksheet = base.sheets.find(sheet => sheet.name === name);
            const submittedCells = baseChanges?.get(name);
            for (const [cellAddress, entry] of cells) {
                const size = cellChangeSize(worksheet, cellAddress, entry, submittedCells?.get(cellAddress));
                if (!size) continue;
                bytes += size + separator;
                if (bytes > requestLimit) return false;
                separator = 1; // One comma between serialized changes, even across sheets.
            }
        }
        return bytes <= requestLimit;
    }

    function applyChanges(worksheet, values, undoing = false) {
        const modified = new Map(pending.get(worksheet.name));
        for (const { address: cellAddress, entry } of values) {
            if (readOnlyCell(worksheet, cellAddress)) {
                setNotice('Cell ' + cellAddress + ' is read-only. The edit could not be applied.');
                return false;
            }
            const previous = entryAt(worksheet, cellAddress);
            if (!sameValue(entry, previous) && (cannotWriteNumber(entry) || cannotWriteNumber(previous))) {
                setNotice(numberPrecisionMessage(cellAddress));
                return false;
            }
            const original = originalEntry(worksheet, cellAddress);
            const validation = validationAt(worksheet, cellAddress);
            if (validation) {
                // This Undo removes a pending value. It never writes the invalid original.
                const cancelsLocalValue = undoing && sameEntry(entry, original) &&
                    !submittedValidationChanges?.get(worksheet.name)?.has(cellAddress);
                if ((!cancelsLocalValue && !validationAcceptsEntry(validation, entry)) ||
                    formatDifference(previous.format, entry.format)) {
                    setNotice(cellAddress + ': ' + (validation.error ?? validationInstruction(validation)));
                    return false;
                }
            }
            if (entry.formula && /^=[ \t\r\n]*IFERROR[ \t\r\n]*\([ \t\r\n]*__xludf\.DUMMYFUNCTION[ \t\r\n]*\(/i.test(entry.value)) {
                setNotice(cellAddress + ': Fixed imported results are read-only.');
                return false;
            }
            if (entry.formula && !sameValue(entry, original) && rangeIndexContains(worksheet.tableInputRows, cellAddress)) {
                setNotice(cellAddress + ': Enter a value. To calculate a whole column, use Set calculated column formula in Table tools.');
                return false;
            }
            if (sameEntry(entry, original)) modified.delete(cellAddress);
            else modified.set(cellAddress, entry);
        }
        const next = new Map(pending);
        if (modified.size) next.set(worksheet.name, modified);
        else next.delete(worksheet.name);
        if (!fitsSaveRequest(next) || (submittedChanges &&
            !fitsSaveRequest(changesAfterSave(next), workbook, submittedChanges, dimensionsAfterSave(dimensions)))) {
            setNotice(requestLimitMessage);
            return false;
        }
        const valuesChanged = values.some(({ address, entry }) => !sameValue(entry, entryAt(worksheet, address)));
        pending = next;
        const addresses = new Set(values.map(change => change.address));
        const calculationChanged = valuesChanged && resetPendingCalculation();
        // Paste and fill establish their new selection before moving any rows.
        if (filterView && !edit) queueMicrotask(refreshFilter);
        if (calculationChanged) renderCharts();
        if (!pending.size && !dimensions.size && !conflictRequiresReload) saveError = '';
        indexMatches();
        refreshVisibleCells(addresses, calculationChanged);
        updateValueBar();
        return true;
    }

    function togglePendingSort(sortRange) {
        if (!pendingSorts.delete(sortRange)) pendingSorts.add(sortRange);
    }

    function trackHistoryChange({ sortRange }) {
        // Applying and reversing a sort cancel relative to the same workbook revision.
        if (sortRange) togglePendingSort(sortRange);
        if (!pending.size && !submittedChanges) pendingSorts.clear();
    }

    function record(values, sortRange) {
        if (applyingStructure || (!edit && !hasVisibleSelection())) return false;
        const changes = [];
        for (const change of values) {
            if (!change) return false;
            if (filterView && !positionVisible(parseAddress(change.address))) {
                setNotice('Clear the filter view before changing hidden cells.');
                return false;
            }
            const previous = entryAt(currentSheet, change.address);
            const entry = { ...change.entry, format: change.entry.format ?? previous.format };
            entry.numeric ??= !entry.formula && inputIsNumber(currentSheet, change.address, entry.value);
            if (sameEntry(previous, entry)) continue;
            changes.push({ address: change.address, previous, entry });
            // A transaction can revert an entire pending batch and create a new batch.
            if (changes.length > 2 * changeLimit) {
                setNotice(requestLimitMessage);
                return false;
            }
        }
        if (!changes.length) return true;
        if (!applyChanges(currentSheet, changes)) return false;
        const transaction = { sheet: currentSheet.name, changes, sortRange };
        trackHistoryChange(transaction);
        undo.push(transaction);
        redo.length = 0;
        updateNotice();
        updateControls();
        if (!edit) session.changed();
        return true;
    }

    function historyBlocked(transaction) {
        return !transaction || Boolean(transaction.restore && (peerRefreshPending || conflictRequiresReload || session.recoveryMessage));
    }

    function canUseHistory(transaction) {
        return !applyingStructure && (sheetCommands.has(transaction?.command?.kind)
            ? canWriteSheets() : !readOnlySheet(currentSheet));
    }

    function submittedUndoCell(transaction) {
        if (!transaction || transaction.restore) return;
        const cells = submittedValidationChanges?.get(transaction.sheet);
        return cells && transaction.changes.find(({ address, previous }) =>
            cells.has(address) && sameValue(previous, cells.get(address)))?.address;
    }

    function applyHistory(undoing) {
        const source = undoing ? undo : redo;
        if (!canUseHistory(source.at(-1)) || worksheetDialogOpen() || !finishEdit()) return;
        const transaction = source.at(-1);
        if (historyBlocked(transaction)) return;
        if (undoing && submittedUndoCell(transaction)) {
            setNotice();
            return;
        }
        if (!switchSheet(transaction.sheet)) return;
        setNotice();
        // Undo may target the edit that just made a row stop matching.
        if (filterView && (transaction.restore ||
            transaction.changes.some(change => filterView.hidden.has(parseAddress(change.address).row)))) clearFilter();
        if (transaction.restore) {
            void runStructure(transaction.command, { transaction, undoing });
            return;
        }
        const restored = transaction.resized ? changeDimensions(transaction.resized, undoing) :
            applyChanges(currentSheet, transaction.changes.map(({ address, previous, entry }) => ({
            address,
            entry: applyEntryDifference(undoing ? entry : previous, undoing ? previous : entry, entryAt(currentSheet, address))
        })), undoing);
        if (!restored) return;
        trackHistoryChange(transaction);
        source.pop();
        (undoing ? redo : undo).push(transaction);
        updateNotice();
        updateControls();
        session.changed();
        grid.focus({ preventScroll: true });
    }

    function applyFormat(property, value) {
        if (!canEditSelection() || worksheetDialogOpen() || applyingStructure || !finishSelectionEdit()) return false;
        setNotice();
        const applied = record(formatChanges(property, value));
        if (applied) formatToolsButton.setAttribute('aria-expanded', 'false');
        if (document.activeElement !== fontInputs[property])
            grid.focus({ preventScroll: true });
        return applied;
    }

    function sameNumberPreset(first, second) {
        return first.numberFormat === second.numberFormat && first.numberCode === second.numberCode &&
            (first.decimals ?? 2) === (second.decimals ?? 2) &&
            (first.currency ?? 'USD') === (second.currency ?? 'USD') && Boolean(first.grouped) === Boolean(second.grouped);
    }

    function changeNumberPreset(format, cellAddress, action) {
        if (action.numberCode) {
            if (format.numberCode === action.numberCode) return format;
            return { ...format, numberFormat: 'custom', numberCode: action.numberCode, numberFormatId: undefined,
                decimals: undefined, currency: undefined, grouped: undefined };
        }
        if (typeof action === 'string') {
            if (format.numberFormat === action) return format;
            return { ...format, numberFormat: action, numberCode: undefined, numberFormatId: undefined, decimals: undefined,
                currency: undefined, grouped: undefined };
        }
        if (action.currency) {
            if (format.numberFormat === 'currency' && (format.currency ?? 'USD') === action.currency) return format;
            return { ...format, numberFormat: 'currency', currency: action.currency, decimals: format.decimals ?? 2,
                numberCode: undefined, numberFormatId: undefined, grouped: undefined };
        }
        if (action.grouped !== undefined) {
            if (Boolean(format.grouped) === action.grouped || ['currency', 'date'].includes(format.numberFormat)) return format;
            return { ...format, numberFormat: format.numberFormat === 'general' ? 'number' : format.numberFormat,
                numberFormatId: undefined, decimals: decimalCount(format, cellAddress), grouped: action.grouped || undefined };
        }
        const decimals = decimalCount(format, cellAddress) + action.step;
        if (format.numberFormat === 'date' || decimals < 0 || decimals > 15) return format;
        return { ...format, numberFormat: format.numberFormat === 'general' ? 'number' : format.numberFormat,
            numberFormatId: undefined, decimals, currency: format.numberFormat === 'currency' ? format.currency ?? 'USD' : undefined };
    }

    function* formatChanges(property, value) {
        for (const cellAddress of selectedAddresses(bounds())) {
            const entry = entryAt(currentSheet, cellAddress);
            if (readOnlyCell(currentSheet, cellAddress) || validationAt(currentSheet, cellAddress)) {
                setNotice('The selection includes read-only cell ' + cellAddress + '.');
                yield null;
                return;
            }
            if (property === 'numberFormat') {
                if (unsupportedNumberFormat(entry.format)) {
                    setNotice(customFormatHelp);
                    yield null;
                    return;
                }
                const format = changeNumberPreset(entry.format, cellAddress, value);
                const date = value === 'date' && !entry.formula && !entry.numeric &&
                    dateEntry(entry.value, format, currentSheet, cellAddress);
                if (date || format !== entry.format) yield { address: cellAddress, entry: date || { ...entry, format } };
                continue;
            }
            if (sameFormatValue(entry.format[property], value)) continue;
            if (entry.format[property]?.style === 'unsupported') {
                setNotice('Use Excel to change the unsupported border in ' + cellAddress + '.');
                yield null;
                return;
            }
            if (property === 'fontName' && !validFontName(entry.format.fontName)) {
                setNotice('The original font in ' + cellAddress + ' cannot be restored here. Change it in Excel.');
                yield null;
                return;
            }
            const format = { ...entry.format, [property]: value };
            for (const reference of formatReferences[property] ?? []) delete format[reference];
            yield { address: cellAddress, entry: { ...entry, format } };
        }
    }

    function toggleFormat(property, button) {
        if (!button.disabled) applyFormat(property, button.getAttribute('aria-pressed') !== 'true');
    }

    function editWorksheet() {
        return workbook.sheets.find(worksheet => worksheet.name === edit?.sheet);
    }

    function acceptsFormula(worksheet, cellAddress) {
        return worksheet && !applyingStructure && !worksheetDialogOpen() && !readOnlyCell(worksheet, cellAddress) &&
            !validationAt(worksheet, cellAddress) && !rangeIndexContains(worksheet.tableInputRows, cellAddress);
    }

    function canPickReference() {
        return formulaHelp && edit?.formula && !edit.composing && edit.value.length <= cellLengthLimit &&
            acceptsFormula(editWorksheet(), edit.address);
    }

    function functionTarget() {
        if (!currentSheet || edit?.composing || !edit && !hasVisibleSelection()) return;
        const worksheet = edit ? editWorksheet() : currentSheet;
        if (!worksheet) return;
        const cellAddress = edit?.address ?? address(active);
        const { value, formula, numeric } = edit ? draftEntry() : entryAt(worksheet, cellAddress);
        return {
            value: edit?.value ?? value, formula, numeric, input: edit?.input,
            date1904: worksheet.date1904, editable: acceptsFormula(worksheet, cellAddress)
        };
    }

    function insertFunction(value, caret) {
        if (!edit && !beginEdit(valueBar)) return;
        const { input } = edit;
        input.focus({ preventScroll: true });
        edit.atStart = true;
        input.setRangeText(value, 0, input.value.length, 'end');
        input.setSelectionRange(caret, caret);
        input.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertReplacementText' }));
    }

    function formulaOperand() {
        if (!canPickReference()) return;
        const { input, referencePick } = edit;
        if (referencePick?.end === input.selectionStart && input.selectionStart === input.selectionEnd) return referencePick;
        return formulaHelp.operand(input, edit.sheet);
    }

    function isFormulaSheetControl(target) {
        return Boolean(target && (target === sheetPicker || tabs.contains(target)) && formulaOperand());
    }

    function updateFormulaHelp() {
        if (!formulaHelp) return;
        grid.toggleAttribute('data-picking-reference', Boolean(formulaOperand()));
        if (canPickReference() && edit.input === edit.input.ownerDocument.activeElement) {
            formulaHelp.update(edit.input, currentSheet.name, edit.sheet);
            if (frozenRows || frozenColumns) positionReferences();
        } else {
            formulaHelp.clear();
        }
    }

    function switchReferenceSheet(name) {
        if (!edit.originView) {
            edit.originView = { active, end, left: grid.scrollLeft, top: grid.scrollTop };
        }
        const { selectionStart, selectionEnd, selectionDirection } = edit.input;
        if (edit.input === editor) {
            edit.input = valueBar;
            valueBar.value = edit.value;
            editor.hidden = true;
        }
        if (name === edit.sheet) {
            switchToSheet(name, edit.originView);
            edit.originView = undefined;
        } else {
            switchToSheet(name);
        }
        valueBar.focus({ preventScroll: true });
        valueBar.setSelectionRange(selectionStart, selectionEnd, selectionDirection);
        updateFormulaHelp();
    }

    // Header cells stay locked for paste, fill, clear and all ordinary cell writes.
    function canRenameHeader(worksheet, key) {
        return workbook?.canWrite && !readOnlySheet(worksheet) &&
            worksheet.editableHeaders.has(key) && !worksheet.links.has(key) && !worksheet.internalLinks.has(key) &&
            !worksheet.blockedLinks.has(key);
    }

    function canEditHeader(key) {
        return canRenameHeader(currentSheet, key) && canAuthorStructure() && !worksheetDialogOpen() &&
            !filterView && !peerRefreshPending;
    }

    function beginEdit(input, replacement) {
        if (applyingStructure || !hasVisibleSelection()) return false;
        const cellAddress = address(active);
        const header = canEditHeader(cellAddress);
        if (!header && readOnlyCell(currentSheet, cellAddress)) return false;
        pasteTextTarget = undefined;
        const original = { ...entryAt(currentSheet, cellAddress) };
        original.value = original.value.replace(/\r\n?/g, '\n');
        const value = replacement ?? original.value;
        const formula = !header && (replacement === undefined ? original.formula : value.startsWith('='));
        edit = { input, original, sheet: currentSheet.name, address: cellAddress, value, formula, header, interpret: replacement !== undefined,
            textPrefix: replacement?.startsWith("'") };
        paintRowLabels(renderedRows.get(active.row));
        input.value = value;
        if (input === editor) {
            reveal(active);
            placeBox(editor, activeBox());
            editor.inputMode = validationInputMode(validationAt(currentSheet, cellAddress));
            editor.setAttribute('aria-label', (header ? 'Rename table header ' : 'Edit ') + cellAddress);
            editor.hidden = false;
            editor.focus({ preventScroll: true });
            editor.setSelectionRange(editor.value.length, editor.value.length);
        }
        setNotice();
        updateValueBar();
        updateControls();
        updateFormulaHelp();
        if (editChanged()) session.changed();
        return true;
    }

    async function renameHeader(draft, attempt, afterRename) {
        const { address: range, sheet, input, value } = draft;
        const name = value.trim();
        if (!name || name.length > 255 || /[\p{Cc}]|_x[\da-f]{4}_/iu.test(name)) {
            setNotice('Enter a unique table header of 1 to 255 characters without control characters.');
            input.focus({ preventScroll: true });
            return false;
        }
        if (!canEditHeader(range)) {
            setNotice('Copy your header and review the table before renaming it.');
            return false;
        }
        // Only ordinary edits belong in the preliminary cell save. Keep the header
        // draft separate until the version-checked table change succeeds.
        edit = null;
        editor.hidden = true;
        const saved = await runStructure({ kind: 'renameTableHeader', sheet, range, name }, { attempt, headerDraft: draft });
        if (saved) {
            if (address(active) === range) afterRename?.();
            return true;
        }
        select(parseAddress(range));
        edit = draft;
        input.value = value;
        paintRowLabels(renderedRows.get(active.row));
        if (input === editor) {
            placeBox(editor, activeBox());
            editor.hidden = false;
        }
        updateValueBar();
        updateControls();
        input.focus({ preventScroll: true });
        session.changed();
        return false;
    }

    function finishEdit(cancel = false, afterRename) {
        if (!edit) return true;
        formulaHelp?.closePanel();
        if (edit.composing && !cancel) return false;
        referenceDrag = undefined;
        const { address: cellAddress } = edit;
        if (edit.sheet !== currentSheet.name && !switchToSheet(edit.sheet, edit.originView)) return false;
        edit.originView = undefined;
        if (!cancel && editChanged()) {
            const entry = draftEntry();
            if (edit.header) {
                void renameHeader(edit, undefined, afterRename);
                return false;
            }
            if (entry.value.length > cellLengthLimit) {
                setNotice('A cell can contain up to 32,767 characters.');
                return false;
            }
            if (!record([{ address: cellAddress, entry }])) return false;
        }
        edit = null;
        refreshFilter();
        paintRowLabels(renderedRows.get(parseAddress(cellAddress).row));
        updateFormulaHelp();
        editor.hidden = true;
        setNotice();
        updateValueBar();
        updateControls();
        session.changed();
        return true;
    }

    // A filter can move the selection as soon as the edited row stops matching.
    // Never redirect a command intended for that row to its neighbor or the header.
    function finishSelectionEdit() {
        const target = filterView && edit && rangeLabel(bounds());
        if (!finishEdit()) return false;
        if (target && (!hasVisibleSelection() || target !== rangeLabel(bounds()))) {
            setNotice('The edited row no longer matches the filter. Select a visible cell and try again.');
            grid.focus({ preventScroll: true });
            return false;
        }
        return true;
    }

    function draftEntry() {
        const { address: cellAddress, value, formula, original, interpret, textPrefix } = edit;
        if (!interpret) return original;
        if (edit.header) return { value, formula: false, numeric: false };
        const worksheet = editWorksheet();
        if (!formula && textPrefix && (storedNumberPattern.test(value.slice(1)) ||
            dateSerial(value.slice(1), worksheet?.date1904) != null))
            return { value: value.slice(1), formula: false, numeric: false, literalType: 'string' };
        if (!formula && worksheet && ['general', 'date'].includes(original.format.numberFormat) &&
            !validationAt(worksheet, cellAddress)) {
            const date = dateEntry(value, original.format, worksheet, cellAddress);
            if (date) return date;
        }
        return { value, formula, numeric: !formula && Boolean(worksheet && inputIsNumber(worksheet, cellAddress, value)) };
    }

    function positionFromEvent(event) {
        return positionFromCell(event.target);
    }

    function positionFromCell(target) {
        const cell = target?.closest('.cell');
        return cell ? { row: Number(cell.dataset.row), column: Number(cell.dataset.column) } : null;
    }

    function writePickedReference(pick, position) {
        if (!edit || edit !== pick.edit) return;
        const first = pick.endpointSheet ? position : pick.position;
        const start = address({ row: Math.min(first.row, position.row), column: Math.min(first.column, position.column) });
        const end = address({ row: Math.max(first.row, position.row), column: Math.max(first.column, position.column) });
        const qualifier = pick.endpointSheet || edit.sheet === currentSheet.name
            ? '' : "'" + currentSheet.name.replaceAll("'", "''") + "'!";
        const text = qualifier + start + (start === end ? '' : ':' + end);
        if (pick.text === text) return;
        const input = edit.input;
        if (input.value.length - (pick.end - pick.start) + text.length > cellLengthLimit) {
            setNotice('A cell can contain up to 32,767 characters.');
            return;
        }
        input.focus({ preventScroll: true });
        formulaHelp.replace(input, text, pick);
        pick.text = text;
        pick.end = pick.start + text.length;
        edit.referencePick = { start: pick.start, end: pick.end, endpointSheet: pick.endpointSheet };
        updateFormulaHelp();
    }

    function startReferencePick(event, position, pointerId) {
        if (event.button !== 0 || !position || event.ctrlKey || event.metaKey || event.altKey || event.shiftKey) return false;
        const operand = formulaOperand();
        if (!operand) return false;
        event.preventDefault();
        formulaHelp.closePanel();
        referenceClick = event.type !== 'click';
        if (operand.endpointSheet && operand.endpointSheet.toUpperCase() !== currentSheet.name.toUpperCase()) {
            setNotice('Pick the end of the range on ' + operand.endpointSheet + '.');
            return true;
        }
        const pick = { ...operand, position, edit, pointerId };
        if (event.type !== 'click') referenceDrag = pick;
        writePickedReference(pick, position);
        return true;
    }

    function setExtending(enabled) {
        if (extending === enabled) return;
        extending = enabled;
        extendButton.setAttribute('aria-pressed', enabled);
        extendViewButton.setAttribute('aria-pressed', enabled);
        element('extend-help').hidden = !enabled;
    }

    for (const button of [extendButton, extendViewButton]) button.addEventListener('click', () => {
        if (button.disabled || !finishEdit()) return;
        viewToolsButton.setAttribute('aria-expanded', 'false');
        setExtending(!extending);
        grid.focus({ preventScroll: true });
    });

    function goToRange(cells, sheet) {
        if (applyingStructure || !finishEdit() || (sheet && sheet !== currentSheet.name && !switchSheet(sheet))) return;
        if (selectedChart) selectChart();
        leaveGrid = false;
        setNotice();
        // Keep explicitly entered hidden coordinates available for row and column sizing.
        const namedPosition = position => positionVisible(position) ? anchorAt(position) : position;
        active = namedPosition(cells[0]);
        end = namedPosition(cells.at(-1));
        if (sheet && (active !== cells[0] || end !== cells.at(-1))) {
            // A merged corner must not silently change a named rectangle.
            end = { ...cells.at(-1), rangeOrigin: cells[0] };
        }
        showSelection(active);
        grid.focus({ preventScroll: true });
    }

    function namedRangeKey(name, localSheet) {
        return (localSheet ? localSheet + '!' + name : name).toUpperCase();
    }

    function resolveNamedRange(text) {
        const separator = text.lastIndexOf('!');
        if (separator < 0) return workbook.namedRanges.get(namedRangeKey(text, currentSheet.name)) ??
            workbook.namedRanges.get(namedRangeKey(text));
        const label = text.slice(0, separator);
        const sheet = label.startsWith("'") && label.endsWith("'") ? label.slice(1, -1).replaceAll("''", "'") : label;
        if (sheet) return workbook.namedRanges.get(namedRangeKey(text.slice(separator + 1), sheet));
    }

    const invalidRange = 'Enter a defined name or a cell or range within ' + gridRange + ', such as B2 or A1:C10.';
    nameBox.addEventListener('focus', () => nameBox.select());
    nameBox.addEventListener('blur', event => {
        if (event.relatedTarget?.closest('.editor-command-panel, .editor-command-trigger')) return;
        nameBox.removeAttribute('aria-invalid');
        if (notice === invalidRange) setNotice();
        updateValueBar();
    });
    nameBox.addEventListener('keydown', event => {
        if (!event.isComposing && event.altKey && event.key === 'ArrowDown') {
            event.preventDefault();
            namesButton.click();
            return;
        }
        if (event.isComposing || !['Enter', 'Escape'].includes(event.key)) return;
        event.preventDefault();
        if (event.key === 'Enter') {
            const name = resolveNamedRange(nameBox.value.trim());
            const cells = name?.cells ?? nameBox.value.split(':').map(parseAddress);
            if (cells.length > 2 || cells.some(cell => !cell)) {
                nameBox.setAttribute('aria-invalid', 'true');
                setNotice(invalidRange);
                nameBox.select();
                return;
            }
            return goToRange(cells, name?.sheet);
        }
        grid.focus({ preventScroll: true });
    });

    const expandFormula = element('expand-formula');
    expandFormula.addEventListener('click', () => {
        const expanded = expandFormula.getAttribute('aria-expanded') === 'true';
        expandFormula.setAttribute('aria-expanded', !expanded);
        expandFormula.title = expanded ? 'Expand formula bar' : 'Collapse formula bar';
        expandFormula.setAttribute('aria-label', expandFormula.title);
        if (currentSheet) reveal(active);
    });

    grid.addEventListener('scroll', scheduleRender, { passive: true });
    new ResizeObserver(scheduleRender).observe(grid);
    grid.addEventListener('pointerdown', event => {
        if (event.pointerType === 'mouse') return;
        referenceClick = false;
        const position = positionFromEvent(event);
        if (startReferencePick(event, position, event.pointerId)) {
            if (referenceDrag) grid.setPointerCapture?.(event.pointerId);
        } else if (edit?.composing && position) {
            event.preventDefault();
        }
    });
    grid.addEventListener('pointermove', event => {
        if (!referenceDrag || referenceDrag.pointerId !== event.pointerId) return;
        const target = document.elementFromPoint?.(event.clientX, event.clientY) ?? event.target;
        const position = grid.contains(target) && positionFromCell(target);
        if (position) writePickedReference(referenceDrag, position);
    });
    for (const type of ['pointerup', 'pointercancel', 'lostpointercapture']) {
        grid.addEventListener(type, event => {
            if (referenceDrag?.pointerId === event.pointerId) referenceDrag = undefined;
        });
    }
    grid.addEventListener('mousedown', event => {
        referenceClick = false;
        pressedLink = null;
        if (event.button === 2 && edit && event.target.closest('.cell, .row-header, .column-header, .workbook-chart')) {
            event.preventDefault();
        }
        const position = positionFromEvent(event);
        if (event.button !== 0 || !position) return;
        event.preventDefault();
        if (edit?.composing || startReferencePick(event, position)) return;
        const viewedSheet = currentSheet.name;
        if (!event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey && !extending) {
            const link = currentSheet.internalLinks.get(address(position));
            if (link && (!edit || edit.sheet === viewedSheet)) pressedLink = { link, position, deferSelection: Boolean(edit) };
        }
        // Committing a draft redraws the cells. Keep the click target in place until activation.
        if (pressedLink?.deferSelection) {
            dragging = true;
            return;
        }
        if (!finishEdit(false, () => select(position)) || currentSheet.name !== viewedSheet) return;
        leaveGrid = false;
        dragging = true;
        select(position, event.shiftKey || extending, false);
        grid.focus({ preventScroll: true });
    });
    grid.addEventListener('mousemove', event => {
        if (referenceDrag && referenceDrag.pointerId === undefined) {
            const position = positionFromEvent(event);
            if (!(event.buttons & 1)) referenceDrag = undefined;
            else if (position) writePickedReference(referenceDrag, position);
            return;
        }
        if (!dragging) return;
        if (!(event.buttons & 1)) {
            finishDrag();
            return;
        }
        const position = positionFromEvent(event);
        const previous = pressedLink?.position ?? end;
        if (position?.row === previous.row && position.column === previous.column) return;
        const startingLink = pressedLink;
        pressedLink = null;
        if (startingLink?.deferSelection) {
            if (!finishEdit()) {
                finishDrag();
                return;
            }
            leaveGrid = false;
            select(startingLink.position, false, false);
            grid.focus({ preventScroll: true });
        }
        if (position) select(position, true, false);
    });
    function finishDrag() {
        referenceDrag = undefined;
        if (!dragging) return;
        dragging = false;
        updateSelectionDetails();
        updateDataControls();
    }

    document.addEventListener('mouseup', finishDrag);
    window.addEventListener('blur', finishDrag);
    // Touch and assistive activation can send a click without a preceding mouse event.
    grid.addEventListener('click', event => {
        if (referenceClick) {
            referenceClick = false;
            event.preventDefault();
            return;
        }
        const startingLink = pressedLink;
        pressedLink = undefined;
        const position = positionFromEvent(event);
        if (!position) return;
        if (edit?.composing || startReferencePick(event, position)) return;
        const viewedSheet = currentSheet.name;
        const link = currentSheet.internalLinks.get(address(position));
        const directActivation = event.detail === 0 || event.pointerType === 'touch';
        const activatesLink = startingLink === undefined ? directActivation :
            startingLink?.link === link && (directActivation || event.detail === 1);
        if (event.button === 0 && link && activatesLink && (!edit || edit.sheet === viewedSheet) &&
            !event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey && !extending) {
            event.preventDefault();
            followInternalLink(link);
            return;
        }
        if (!directActivation || (!edit && position.row === end.row && position.column === end.column && !extending)) return;
        if (!finishEdit() || currentSheet.name !== viewedSheet) return;
        leaveGrid = false;
        select(position, event.shiftKey || extending, false);
        grid.focus({ preventScroll: true });
    });
    grid.addEventListener('dblclick', event => {
        // Pointer capture for a resize can retarget the double-click to the grid.
        const hit = event.target === grid ? document.elementFromPoint(event.clientX, event.clientY) : event.target;
        if (hit?.classList.contains('axis-divider') && grid.contains(hit)) {
            event.preventDefault();
            autoFitAxis(hit.dataset.axis, Number(hit.dataset.index));
            return;
        }
        if (!formulaOperand() && positionFromEvent(event) && finishEdit()) beginEdit(editor);
    });
    grid.addEventListener('contextmenu', event => {
        const position = positionFromEvent(event);
        if (!position) return;
        const cell = event.target.closest('.cell');
        if (!canOpenContextMenu(cell)) return;
        if (!hasVisibleSelection() || !cellInRange(cell, position.row, position.column, paintedRange)) {
            select(position, false, false);
        }
        openCellContextMenu(cell, event);
    });

    valueBar.addEventListener('focus', () => {
        if (edit?.input === valueBar || !finishEdit()) return;
        beginEdit(valueBar);
    });
    function inWorksheetTools(target) {
        return toolbar.contains(target) || worksheetHelp.contains(target) || functionButton.contains(target) ||
            functionPanel.contains(target) || target?.closest('.editor-command-trigger');
    }

    document.addEventListener('focusout', event => {
        const next = event.relatedTarget;
        if (edit && next && next !== edit.input && inWorksheetTools(event.target) &&
            !inWorksheetTools(next) && !isFormulaSheetControl(next)) finishEdit();
    });

    for (const input of [valueBar, editor]) {
        for (const event of ['focus', 'click', 'select', 'selectionchange']) {
            input.addEventListener(event, updateFormulaHelp);
        }
        input.addEventListener('compositionstart', () => {
            if (edit?.input !== input) return;
            edit.composing = true;
            updateFormulaHelp();
        });
        input.addEventListener('compositionend', () => {
            if (edit?.input !== input) return;
            edit.composing = false;
            updateFormulaHelp();
        });
        input.addEventListener('beforeinput', () => {
            if (input === valueBar && !edit && !valueBar.readOnly) beginEdit(valueBar);
            if (edit?.input === input) edit.atStart = input.selectionStart === 0;
        });
        input.addEventListener('input', event => {
            formulaHelp?.closePanel();
            if (input === valueBar && !edit && !valueBar.readOnly && beginEdit(valueBar, valueBar.value)) {
                edit.atStart = true;
            }
            if (edit?.input !== input) return;
            const inputType = event.inputType ?? '';
            const value = input.value;
            if (edit.header || !value.startsWith('=')) edit.formula = false;
            else if (inputType.startsWith('history') && value === edit.original.value) {
                edit.formula = edit.original.formula;
            } else if (!edit.value.startsWith('=') || (edit.atStart && inputType.startsWith('insert'))) {
                edit.formula = !/^(?:insertFromPaste|insertFromDrop|delete)/.test(inputType);
            }
            if (!value.startsWith("'") || inputType.startsWith('history') && value === edit.original.value) {
                edit.textPrefix = false;
            } else if (!edit.value.startsWith("'") || edit.atStart && inputType.startsWith('insert')) {
                edit.textPrefix = !/^(?:insertFromPaste|insertFromDrop|delete)/.test(inputType);
            }
            edit.value = value;
            edit.referencePick = undefined;
            referenceDrag = event.inputType === 'insertReplacementText' ? referenceDrag : undefined;
            edit.interpret = !(inputType.startsWith('history') && value === edit.original.value);
            edit.atStart = false;
            if (input === editor) valueBar.value = editor.value;
            if (edit.sheet === currentSheet.name && !validationAt(currentSheet, edit.address)) {
                element('cell-state').textContent = edit.header ? 'Table header' : edit.formula ? 'Formula' : '';
            }
            setNotice();
            updateControls();
            updateFormulaHelp();
            session.changed();
        });
        input.addEventListener('blur', event => {
            if (edit?.input === input) {
                formulaHelp?.clear();
                const next = event.relatedTarget;
                const openingPicker = !next && openingReferencePicker;
                openingReferencePicker = false;
                if (!openingPicker && !inWorksheetTools(next) && !isFormulaSheetControl(next)) finishEdit();
            }
        });
        input.addEventListener('focus', updateFormulaHelp);
        input.addEventListener('keydown', event => {
            if (showFunctionPanel(event)) return;
            if (edit?.input !== input || edit.composing || event.isComposing || event.keyCode === 229) return;
            if (event.key === 'F4' && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey &&
                canPickReference() && formulaHelp.cycleReference(input)) {
                event.preventDefault();
                return;
            }
            if (formulaHelp?.keydown(event) || !['Escape', 'Enter', 'Tab'].includes(event.key)) return;
            event.preventDefault();
            const cancel = event.key === 'Escape';
            const origin = active;
            if (!finishEdit(cancel, () => navigate(event.key, event.shiftKey))) return;
            leaveGrid = cancel;
            if (!cancel && !filterView?.hidden.has(origin.row)) navigate(event.key, event.shiftKey);
            grid.focus({ preventScroll: true });
        });
    }

    const arrows = {
        ArrowUp: [-1, 0],
        ArrowDown: [1, 0],
        ArrowLeft: [0, -1],
        ArrowRight: [0, 1]
    };

    function navigate(key, shift, wholeSheet = false) {
        if (key === 'Tab' && inputColumns) {
            selectInput(shift ? -1 : 1);
            return;
        }
        // A rendered merge can start in a hidden row or column. Move along its first visible row and column.
        const start = nearestVisiblePosition(active);
        if (!start) return;
        if (!hasVisibleSelection()) {
            select(start);
            return;
        }
        if (key === 'Tab') {
            const step = shift ? -1 : 1;
            const currentMerge = mergeAt(active);
            for (let cell = positionIndex(start) + step; cell >= 0 && cell < rowCount * columnCount; cell += step) {
                const row = Math.floor(cell / columnCount);
                const column = cell % columnCount;
                if (!heightOf(row)) {
                    cell = row * columnCount + (step > 0 ? columnCount - 1 : 0);
                } else if (currentMerge && mergeAt({ row, column }) === currentMerge) {
                    cell = row * columnCount + (step > 0 ? currentMerge.right : currentMerge.anchor.column);
                } else if (widthOf(column)) {
                    select({ row, column });
                    return;
                }
            }
            return;
        }
        const extend = (shift || extending) && key !== 'Enter';
        const endpoint = extend && selectionEndVisible() ? end : active;
        const from = endpoint === active ? start : nearestVisiblePosition(endpoint);
        if (key === 'Home' || key === 'End') {
            const last = key === 'End';
            if (wholeSheet && last) {
                select(lastUsedCell(), extend);
                return;
            }
            select({
                row: wholeSheet ? axisStep(rowOffsets, -1, 1) ?? from.row : from.row,
                column: axisStep(columnOffsets, last ? columnCount : -1, last ? -1 : 1) ?? from.column
            }, extend);
            return;
        }
        if (key === 'PageDown' || key === 'PageUp') {
            const step = key === 'PageDown' ? 1 : -1;
            const distance = Math.max(headingHeight, grid.clientHeight - topOf(frozenRows));
            const row = indexAt(rowOffsets, topOf(from.row) + step * distance);
            select({ ...from, row: heightOf(row) ? row : axisStep(rowOffsets, row, step) ?? from.row }, extend);
            return;
        }
        const [rowDelta, columnDelta] = key === 'Enter' ? [shift ? -1 : 1, 0] : arrows[key];
        if (wholeSheet) {
            select(dataBoundary(from, rowDelta, columnDelta), extend);
        } else {
            select(stepCell(from, rowDelta, columnDelta) ?? from, extend);
        }
    }

    function stepCell(from, rowDelta, columnDelta) {
        const merge = mergeAt(from);
        const row = merge && rowDelta ? (rowDelta > 0 ? merge.bottom : merge.anchor.row) : from.row;
        const column = merge && columnDelta ? (columnDelta > 0 ? merge.right : merge.anchor.column) : from.column;
        const nextRow = axisStep(rowOffsets, row, rowDelta);
        const nextColumn = axisStep(columnOffsets, column, columnDelta);
        if (nextRow !== null && nextColumn !== null) return { row: nextRow, column: nextColumn };
    }

    function dataBoundary(from, rowDelta, columnDelta) {
        const occupied = position => !isBlankEntry(entryAt(currentSheet, address(anchorAt(position))));
        const first = stepCell(from, rowDelta, columnDelta);
        if (!first) return from;
        const contiguous = occupied(from) && occupied(first);
        let last = from;
        for (let next = first; next; next = stepCell(next, rowDelta, columnDelta)) {
            if (contiguous && !occupied(next)) break;
            last = next;
            if (!contiguous && occupied(next)) break;
        }
        return last;
    }

    function lastUsedCell() {
        let row = 0;
        let column = 0;
        function used(cellAddress, { row: cellRow, column: cellColumn }) {
            const entry = entryAt(currentSheet, cellAddress);
            const inherited = currentSheet.rowFormats.get(cellRow) ?? currentSheet.columnFormats.get(cellColumn) ?? currentSheet.defaultFormat;
            return !isBlankEntry(entry) || currentSheet.internalLinks.has(cellAddress) ||
                (inherited !== entry.format && Boolean(formatDifference(inherited, entry.format)));
        }
        function include(cellAddress) {
            const position = parseAddress(cellAddress);
            if (!used(cellAddress, position)) return;
            row = Math.max(row, position.row);
            column = Math.max(column, position.column);
        }
        for (const cellAddress of currentSheet.cells.keys()) include(cellAddress);
        for (const cellAddress of pending.get(currentSheet.name)?.keys() ?? []) {
            if (!currentSheet.cells.has(cellAddress)) include(cellAddress);
        }
        for (const cellAddress of currentSheet.internalLinks.keys()) {
            if (!currentSheet.cells.has(cellAddress)) include(cellAddress);
        }
        for (const { anchor, bottom, right } of currentSheet.merges) {
            if ((bottom > row || right > column) && used(address(anchor), anchor)) {
                row = Math.max(row, bottom);
                column = Math.max(column, right);
            }
        }
        return {
            row: heightOf(row) ? row : axisStep(rowOffsets, row, -1) ?? axisStep(rowOffsets, row, 1) ?? row,
            column: widthOf(column) ? column : axisStep(columnOffsets, column, -1) ?? axisStep(columnOffsets, column, 1) ?? column
        };
    }

    function axisStep(offsets, start, step) {
        if (!step) return start;
        for (let index = start + step; index >= 0 && index < offsets.length - 1; index += step) {
            if (offsets[index + 1] > offsets[index]) return index;
        }
        return null;
    }

    function applyRange(top, left, matrix, copied, mode) {
        if (readOnlySheet(currentSheet) || !finishEdit()) return;
        const width = Math.max(...matrix.map(row => row.length));
        const first = { row: top, column: left };
        const last = { row: top + matrix.length - 1, column: left + width - 1 };
        if (last.row >= rowCount || last.column >= columnCount) {
            setNotice('The pasted range must fit within ' + gridRange + '.');
            return;
        }
        if (!hasVisibleSelection() || !positionVisible(first) || !positionVisible(last)) {
            setNotice('Paste needs a visible destination range. Nothing was pasted.');
            return;
        }
        if (matrix.some(row => row.some(value => value.length > cellLengthLimit))) {
            setNotice('A cell can contain up to 32,767 characters.');
            return;
        }
        const result = { skipped: 0 };
        if (!record(pasteChanges(top, left, matrix, width, copied, result, mode))) return;
        // Even an entirely covered paste must retire the previous Delete range.
        active = cellVisible(first) ? first : result.firstWritable ?? first;
        end = { ...last, rangeOrigin: first };
        showSelection(active);
        reportSkipped(result.skipped);
    }

    function reportSkipped(skipped) {
        setNotice(skipped ? 'Skipped ' + skipped + (skipped === 1 ? ' read-only cell.' : ' read-only cells.') : '');
    }

    function* pasteChanges(top, left, matrix, width, copied, result, mode) {
        for (const [rowOffset, row] of matrix.entries()) {
            for (const [columnOffset, text] of row.entries()) {
                const position = { row: top + rowOffset, column: left + columnOffset };
                const cellAddress = address(position);
                if (!positionVisible(position)) {
                    setNotice('Paste needs a visible destination range. Check ' + cellAddress + '. Nothing was pasted.');
                    yield null;
                    return;
                }
                if (!cellVisible(position) || readOnlyCell(currentSheet, cellAddress) ||
                    mode === 'formatting' && validationAt(currentSheet, cellAddress)) {
                    result.skipped++;
                    continue;
                }
                result.firstWritable ??= position;
                const offset = rowOffset * width + columnOffset;
                const format = copied && mode !== 'values' ? pasteCellFormat(cellAddress, copied.formats[offset]) : undefined;
                if (mode === 'formatting') {
                    yield { address: cellAddress, entry: { ...entryAt(currentSheet, cellAddress), format } };
                    continue;
                }
                if (mode === 'values' && copied.results.has(offset)) {
                    const literal = copied.results.get(offset);
                    if (!literal) {
                        setNotice('A copied formula has no current result. Wait for calculation and copy the range again.');
                        yield null;
                        return;
                    }
                    yield { address: cellAddress, entry: literal };
                    continue;
                }
                const formula = copied?.formulas.has(offset) ?? false;
                const value = formula ? shiftedFormula(text, position.row - copied.sourceRows[rowOffset], left - copied.left) : text;
                if (value === null) {
                    setNotice('Cannot paste a formula into ' + cellAddress +
                        '. Check the formula syntax and keep references within ' + gridRange + '.');
                    yield null;
                    return;
                }
                const literal = copied?.literals.get(offset);
                yield { address: cellAddress, entry: { value, formula, numeric: copied && (literal?.numeric ?? false),
                    literalType: literal?.literalType, format } };
            }
        }
    }

    function pasteCellFormat(cellAddress, source) {
        // Keep each property that cannot be copied or restored on undo.
        if (validationAt(currentSheet, cellAddress)) return;
        const target = entryAt(currentSheet, cellAddress).format;
        const format = { ...source };
        if (!validFontName(target.fontName) || !validFontName(source.fontName)) format.fontName = target.fontName;
        if (unsupportedNumberFormat(source) || unsupportedNumberFormat(target)) {
            format.numberFormat = target.numberFormat;
            for (const reference of formatReferences.numberFormat) format[reference] = target[reference];
        }
        for (const key of borderProperties) {
            if (source[key].style === 'unsupported' || target[key].style === 'unsupported') format[key] = target[key];
        }
        return format;
    }

    function isNumber(value) {
        return numberPattern.test(value) && Number.isFinite(Number(value));
    }

    function isEditedNumber(value) {
        // The server's number pattern permits one trailing line feed.
        return value.length <= 32 && fitsExcelNumber(value.endsWith('\n') ? value.slice(0, -1) : value, false);
    }

    function fitsExcelNumber(value, stored) {
        if (!(stored ? storedNumberPattern : numberPattern).test(value)) return false;
        const digits = value.split(/[eE]/, 1)[0].replace(/[+.-]/g, '').replace(/^0+/, '');
        const magnitude = Math.abs(Number(value));
        return (stored || digits.length <= 15) && magnitude <= 9.99999999999999e307 &&
            (!digits.length || magnitude >= 2.2250738585072014e-308);
    }

    function hasCanonicalNumberSpelling(value) {
        const number = Number(value);
        if (Object.is(number, -0)) return value === '-0';
        const magnitude = Math.abs(number);
        if (magnitude === 0 || magnitude >= 1e-4 && magnitude < 1e17) return value === String(number);
        // ExcelCellValue.Number uses .NET's invariant round-trip format.
        const [mantissa, exponent] = number.toExponential().split('e');
        return value === mantissa + 'E' + exponent[0] + exponent.slice(1).padStart(2, '0');
    }

    function inputIsNumber(worksheet, cellAddress, value) {
        if (!isEditedNumber(value)) return false;
        const validation = validationAt(worksheet, cellAddress);
        return !validation?.choices || validation.literalList;
    }

    function cannotWriteNumber(entry) {
        return entry.numeric && (entry.literalType === 'number'
            ? entry.value.length > 32 || !fitsExcelNumber(entry.value, true) : !isEditedNumber(entry.value));
    }

    function numberPrecisionMessage(cellAddress) {
        return 'The edit at ' + cellAddress + ' would require saving a stored number outside the browser\'s supported numeric limits. Use Excel for this edit.';
    }

    const formulaIdentifier = /[\p{L}_][\p{L}\p{Nd}_.]*/u.source;
    const quotedSheet = /'(?:[^'\[\]:*?\/\\\p{Cc}]|'')+'/u.source;
    const tableCaption = /(?:'[\[\]@#']|[^\[\]@#'\p{Cc}])+/u.source;
    const tableSection = /#(?:All|Data|Headers|Totals|This Row)/.source;
    const tableColumn = `\\[${tableCaption}\\]`;
    const tableColumns = `${tableColumn}(?: *: *${tableColumn})?`;
    const currentRowSelector = ` *@(?: *${tableColumns} *|${tableCaption})`;
    const pairedSections = /\[#Data\] *, *\[#(?:Headers|Totals)\]|\[#(?:Headers|Totals)\] *, *\[#Data\]/.source;
    const sectionAndColumns = `(?:\\[${tableSection}\\]|${pairedSections})(?: *, *${tableColumns})?`;
    const qualifiedSelector = new RegExp(
        `(?:${tableCaption}|${currentRowSelector}| *(?:${tableSection}|${sectionAndColumns}|${tableColumns}) *)\\]`, 'iuy');
    // Bare brackets are only supported for current-row references, never workbook qualifiers.
    const unqualifiedSelector = new RegExp(
        `(?:${currentRowSelector}| *(?:#This Row|\\[#This Row\\](?: *, *${tableColumns})?) *)\\]`, 'iuy');
    // Match complete tokens at the current position. The server validates functions and workbook bindings.
    const formulaToken = new RegExp([
        ' +',
        /"(?:[^"\p{Cc}]|"")*"/u.source,
        `(?<call>${formulaIdentifier} *\\()`,
        `(?:(?<table>${formulaIdentifier}) *)?\\[`,
        `(?<sheet>(?:${formulaIdentifier}|${quotedSheet}) *! *)?` +
            /(?<fixedColumn>\$?)(?<letters>[A-Za-z]{1,3})(?<fixedRow>\$?)(?<digits>[1-9]\d*)(?![\p{L}\p{Nd}_.$])/u.source,
        `(?<name>${formulaIdentifier})`,
        /(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?/.source,
        /(?<operator><>|<=|>=|[+*/^&=<>-])|[(),:]/.source
    ].join('|'), 'uy');

    function shiftedFormula(value, rows, columns) {
        if (!value.startsWith('=')) return null;
        const groups = [];
        let previous = 'start';
        let shifted = '=';
        formulaToken.lastIndex = 1;
        while (formulaToken.lastIndex < value.length) {
            const token = formulaToken.exec(value);
            if (!token) return null;
            let [text] = token;
            if (text.startsWith(' ')) {
                shifted += text;
                continue;
            }
            const { call, table, sheet, fixedColumn, letters, fixedRow, digits, name, operator } = token.groups;
            if (table || text === '[') {
                const selector = table ? qualifiedSelector : unqualifiedSelector;
                selector.lastIndex = formulaToken.lastIndex;
                const match = selector.exec(value);
                if (!match) return null;
                text += match[0];
                formulaToken.lastIndex = selector.lastIndex;
            }
            const hasValue = previous === 'value' || previous === 'reference' || previous === 'rangeEnd';
            const emptyArgument = groups.at(-1) && (previous === 'call' || previous === 'comma');
            if (operator) {
                if (!hasValue && (previous === 'range' || (text !== '+' && text !== '-'))) return null;
                previous = 'operator';
            } else if (text === ')') {
                if (!groups.length || (!hasValue && !emptyArgument)) return null;
                groups.pop();
                previous = 'value';
            } else if (text === ',') {
                if (!groups.at(-1) || (!hasValue && !emptyArgument)) return null;
                previous = 'comma';
            } else if (text === ':') {
                if (previous !== 'reference') return null;
                previous = 'range';
            } else {
                if (hasValue || (previous === 'range' && (!letters || sheet))) return null;
                if (letters) {
                    let column = 0;
                    for (const letter of letters.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
                    const row = Number(digits);
                    // A name like XFE1 can look like an address but lie outside Excel's grid.
                    if (column > 16384 || row > 1048576) {
                        if (sheet || fixedColumn || fixedRow || previous === 'range') return null;
                        previous = 'value';
                    } else {
                        const nextRow = row + (fixedRow ? 0 : rows);
                        const nextColumn = column + (fixedColumn ? 0 : columns);
                        if (row > rowCount || column > columnCount ||
                            nextRow < 1 || nextRow > rowCount || nextColumn < 1 || nextColumn > columnCount) return null;
                        text = (sheet ?? '') + fixedColumn + (nextColumn === column ? letters : columnNames[nextColumn - 1]) +
                            fixedRow + (nextRow === row ? digits : nextRow);
                        previous = previous === 'range' ? 'rangeEnd' : 'reference';
                    }
                } else if (call || text === '(') {
                    groups.push(Boolean(call));
                    previous = call ? 'call' : 'group';
                } else {
                    if (name && /^R\d*C\d*$/i.test(name)) return null;
                    previous = 'value';
                }
            }
            shifted += text;
        }
        return !groups.length && ['value', 'reference', 'rangeEnd'].includes(previous) ? shifted : null;
    }

    function fillSelection(down) {
        if ((down ? fillDown : fillRight).disabled || worksheetDialogOpen() || !finishSelectionEdit()) return;
        const range = bounds();
        if (down ? range.top === range.bottom : range.left === range.right) return;
        const source = down ? { ...range, bottom: range.top } : { ...range, right: range.left };
        const target = down ? { ...range, top: range.top + 1 } : { ...range, left: range.left + 1 };
        setNotice();
        const error = fillGeometryError(source) || fillReadOnlyError(source) || fillTargetError(target);
        if (error) setNotice(error);
        else if (record(fillChanges(source, target))) grid.focus({ preventScroll: true });
    }

    function fillGeometryError({ top, bottom, left, right }) {
        const hasHidden = (start, end, size) => {
            for (let index = start; index <= end; index++) {
                if (!size(index)) return true;
            }
            return false;
        };
        if (hasHidden(top, bottom, heightOf) || hasHidden(left, right, widthOf))
            return 'The fill range includes hidden rows or columns. Nothing was filled.';
        if (currentSheet.merges.some(merge => merge.anchor.row <= bottom && merge.bottom >= top &&
            merge.anchor.column <= right && merge.right >= left))
            return 'The fill range includes merged cells. Nothing was filled.';
    }

    function fillReadOnlyError(range) {
        for (const cellAddress of selectedAddresses(range)) {
            if (readOnlyCell(currentSheet, cellAddress))
                return 'The selection includes read-only cell ' + cellAddress + '. Nothing was filled.';
        }
    }

    function fillTargetError(range) {
        const { top, bottom, left, right } = range;
        if ((bottom - top + 1) * (right - left + 1) > changeLimit) return requestLimitMessage;
        return fillGeometryError(range) || fillReadOnlyError(range);
    }

    function* fillChanges(source, targetRange) {
        const height = source.bottom - source.top + 1;
        const width = source.right - source.left + 1;
        const repeat = (index, start, size) => start + ((index - start) % size + size) % size;
        for (let row = targetRange.top; row <= targetRange.bottom; row++) {
            for (let column = targetRange.left; column <= targetRange.right; column++) {
                const target = address({ row, column });
                const sourceRow = repeat(row, source.top, height);
                const sourceColumn = repeat(column, source.left, width);
                const entry = entryAt(currentSheet, address({ row: sourceRow, column: sourceColumn }));
                const value = entry.formula ? shiftedFormula(entry.value, row - sourceRow, column - sourceColumn) : entry.value;
                if (value === null || value.length > cellLengthLimit) {
                    setNotice('Cannot fill ' + target +
                        (value === null ? '. Check the formula syntax and keep references within ' + gridRange + '.'
                            : '. A cell can contain up to 32,767 characters.') + ' Nothing was filled.');
                    yield null;
                    return;
                }
                const { formula, numeric, literalType } = entry;
                yield { address: target, entry: { value, formula, numeric, literalType } };
            }
        }
    }

    function canDragFill() {
        return !fillHandle.hidden && !worksheetDialogOpen() && !applyingStructure &&
            !conflictRequiresReload && !session.recoveryMessage;
    }

    function startFillDrag(event) {
        if (fillDrag || event.button !== 0 || !event.isPrimary) return;
        fillClickPointer = undefined;
        if (event.target !== fillHandle) return;
        event.preventDefault();
        fillClickPointer = event.pointerId;
        if (!canDragFill()) return;
        const source = bounds();
        const error = fillGeometryError(source);
        if (error) {
            setNotice(error);
            return;
        }
        try {
            grid.setPointerCapture(event.pointerId);
        } catch {
            return;
        }
        finishDrag();
        pressedLink = undefined;
        leaveGrid = false;
        setExtending(false);
        grid.focus({ preventScroll: true });
        fillDrag = {
            worksheet: currentSheet, pointerId: event.pointerId, source,
            startX: event.clientX, startY: event.clientY
        };
        grid.classList.add('is-filling');
    }

    function cancelFillDrag(event) {
        if (!fillDrag || (event?.pointerId != null && event.pointerId !== fillDrag.pointerId)) return;
        const { pointerId, frame } = fillDrag;
        fillDrag = undefined;
        if (frame != null) cancelAnimationFrame(frame);
        fillPreview.hidden = true;
        grid.classList.remove('is-filling');
        if (grid.hasPointerCapture(pointerId)) grid.releasePointerCapture(pointerId);
    }

    function fillViewport() {
        const rect = grid.getBoundingClientRect();
        const left = rect.left + grid.clientLeft;
        const top = rect.top + grid.clientTop;
        return { left, top, right: left + grid.clientWidth, bottom: top + grid.clientHeight };
    }

    function updateFillPreview() {
        const drag = fillDrag;
        if (!drag?.moved) return;
        const { source, x, y } = drag;
        const viewport = fillViewport();
        const sheetX = sheetCoordinate(x - viewport.left, columnOffsets, frozenColumns, grid.scrollLeft, grid.clientWidth);
        const sheetY = sheetCoordinate(y - viewport.top, rowOffsets, frozenRows, grid.scrollTop, grid.clientHeight);
        const column = indexAt(columnOffsets, sheetX);
        const row = indexAt(rowOffsets, sheetY);
        const outsideRows = row < source.top || row > source.bottom;
        const outsideColumns = column < source.left || column > source.right;
        if (!outsideRows && !outsideColumns) drag.axis = undefined;
        if (!drag.axis && (outsideRows || outsideColumns)) {
            const vertical = outsideRows ? Math.max(topOf(source.top) - sheetY, sheetY - topOf(source.bottom + 1)) : -Infinity;
            const horizontal = outsideColumns ? Math.max(leftOf(source.left) - sheetX, sheetX - leftOf(source.right + 1)) : -Infinity;
            drag.axis = vertical >= horizontal ? 'row' : 'column';
        }
        let target;
        if (drag.axis === 'row' && outsideRows) {
            target = row < source.top ? { ...source, top: row, bottom: source.top - 1 }
                : { ...source, top: source.bottom + 1, bottom: row };
        } else if (drag.axis === 'column' && outsideColumns) {
            target = column < source.left ? { ...source, left: column, right: source.left - 1 }
                : { ...source, left: source.right + 1, right: column };
        }
        if (target && drag.target && ['top', 'left', 'bottom', 'right'].every(edge => target[edge] === drag.target[edge])) return;
        drag.target = target;
        drag.error = target && fillTargetError(target);
        fillPreview.hidden = !target;
        if (target) {
            placeRange(fillPreview, target);
            fillPreview.toggleAttribute('data-blocked', Boolean(drag.error));
        }
    }

    function sheetCoordinate(point, offsets, frozen, scroll, viewport) {
        const coordinate = Math.max(offsets[0], Math.min(point, viewport - 1));
        return Math.min(offsets.at(-1) - 1, coordinate < offsets[frozen] ? coordinate : coordinate + scroll);
    }

    function scheduleFillScroll() {
        const drag = fillDrag;
        if (!drag?.moved || drag.frame != null) return;
        const viewport = fillViewport();
        const edgeStep = (point, start, end) => {
            const margin = Math.min(24, (end - start) / 3);
            if (point < start + margin) return -Math.min(24, Math.ceil(start + margin - point));
            if (point > end - margin) return Math.min(24, Math.ceil(point - end + margin));
            return 0;
        };
        const scrollX = drag.axis !== 'row' && edgeStep(drag.x, viewport.left + headerWidth, viewport.right);
        const scrollY = drag.axis !== 'column' && edgeStep(drag.y, viewport.top + headingHeight, viewport.bottom);
        if (!scrollX && !scrollY) return;
        drag.frame = requestAnimationFrame(() => {
            drag.frame = undefined;
            const { scrollLeft, scrollTop } = grid;
            grid.scrollLeft = Math.max(0, Math.min(scrollLeft + scrollX, leftOf(columnCount) - grid.clientWidth));
            grid.scrollTop = Math.max(0, Math.min(scrollTop + scrollY, topOf(rowCount) - grid.clientHeight));
            if (grid.scrollLeft === scrollLeft && grid.scrollTop === scrollTop) return;
            updateFillPreview();
            scheduleFillScroll();
        });
    }

    function trackFillDrag(event) {
        const drag = fillDrag;
        drag.x = event.clientX;
        drag.y = event.clientY;
        drag.moved ||= Math.hypot(drag.x - drag.startX, drag.y - drag.startY) >= 4;
        updateFillPreview();
    }

    grid.addEventListener('pointerdown', startFillDrag, true);
    grid.addEventListener('pointermove', event => {
        if (fillDrag?.pointerId !== event.pointerId) return;
        if (!(event.buttons & 1) || !canDragFill()) {
            cancelFillDrag(event);
            return;
        }
        trackFillDrag(event);
        scheduleFillScroll();
    });
    grid.addEventListener('pointerup', event => {
        if (fillDrag?.pointerId !== event.pointerId) return;
        trackFillDrag(event);
        const { source, target, error, worksheet } = fillDrag;
        cancelFillDrag(event);
        if (!target || worksheet !== currentSheet || !canDragFill()) return;
        setNotice(error);
        if (error || !record(fillChanges(source, target))) return;
        end = {
            row: Math.max(source.bottom, target.bottom),
            column: Math.max(source.right, target.right),
            rangeOrigin: { row: Math.min(source.top, target.top), column: Math.min(source.left, target.left) }
        };
        showSelection();
    });
    grid.addEventListener('pointercancel', cancelFillDrag);
    grid.addEventListener('lostpointercapture', event => {
        if (event.target === grid) cancelFillDrag(event);
    });
    grid.addEventListener('blur', cancelFillDrag);
    window.addEventListener('blur', cancelFillDrag);
    grid.addEventListener('scroll', updateFillPreview, { passive: true });
    grid.addEventListener('click', event => {
        // A gesture can lose capture before its synthesized click reaches the grid.
        const fromFill = fillClickPointer != null &&
            (event.pointerId === fillClickPointer || (event.pointerId == null && event.detail > 0));
        if (event.target !== fillHandle && !fromFill) return;
        event.preventDefault();
        event.stopImmediatePropagation();
    }, true);

    function autoSum() {
        if (autoSumButton.disabled || worksheetDialogOpen() || !finishSelectionEdit()) return;
        const { top, bottom, left, right } = bounds();
        const sums = [];
        if (top < bottom) {
            for (let column = left; column <= right; column++) {
                sums.push({
                    target: { row: bottom + 1, column },
                    first: { row: top, column },
                    last: { row: bottom, column }
                });
            }
        } else if (left < right) {
            sums.push({ target: { row: top, column: right + 1 }, first: { row: top, column: left }, last: { row: top, column: right } });
        } else {
            const canSum = position => {
                const cellAddress = address(position);
                return cellDisplay(currentSheet, cellAddress).numeric || entryAt(currentSheet, cellAddress).formula;
            };
            let row = top;
            let column = left;
            while (row > 0 && canSum({ row: row - 1, column })) row--;
            if (row === top) {
                while (column > 0 && canSum({ row, column: column - 1 })) column--;
            }
            if (row === top && column === left) {
                setNotice('Select cells to sum, or select an empty cell below or to the right of your numbers.');
                return;
            }
            const last = row < top ? { row: top - 1, column } : { row, column: left - 1 };
            sums.push({ target: active, first: { row, column }, last });
        }
        const changes = [];
        if (filterView && [...filterView.hidden].some(row => row >= sums[0].first.row && row <= sums[0].last.row)) {
            setNotice('Clear the filter view before summing across hidden rows.');
            return;
        }
        for (const { target, first, last } of sums) {
            if (target.row >= rowCount || target.column >= columnCount) {
                setNotice('AutoSum needs a destination within ' + gridRange + '.');
                return;
            }
            const cellAddress = address(target);
            if (!positionVisible(target) || !cellVisible(target)) {
                setNotice('AutoSum needs a visible destination. Check ' + cellAddress + '.');
                return;
            }
            if (readOnlyCell(currentSheet, cellAddress) || entryAt(currentSheet, cellAddress).value !== '') {
                setNotice('AutoSum needs an empty, editable destination. Check ' + cellAddress + '.');
                return;
            }
            const value = '=SUM(' + address(first) + ':' + address(last) + ')';
            changes.push({ address: cellAddress, entry: { value, formula: true } });
        }
        setNotice();
        if (record(changes)) {
            select(sums[0].target);
            if (sums.length > 1) select(sums.at(-1).target, true);
            grid.focus({ preventScroll: true });
        }
    }

    function rangeLabel({ top, bottom, left, right }) {
        return rangeAddress({ row: top, column: left }, { row: bottom, column: right });
    }

    function updateDataControls() {
        updateClipboardControls();
        filterButton.disabled = !currentSheet || applyingStructure || !filterView && !hasVisibleSelection();
        filterButton.setAttribute('aria-pressed', String(Boolean(filterView)));
        filterClear.hidden = !filterView;
        filterClear.disabled = applyingStructure;
        const range = bounds();
        const { top, bottom, left, right } = range;
        const unavailable = !canEditSelection() || applyingStructure;
        autoSumButton.disabled = unavailable || top === bottom && left === right && containsValidation(range);
        fillDown.disabled = unavailable || top === bottom;
        fillRight.disabled = unavailable || left === right;
        const disabled = unavailable || !canSortSelection(range);
        const direct = !disabled && directTableSort(range);
        for (const button of [sortAscending, sortDescending]) {
            button.disabled = disabled;
            if (direct) button.removeAttribute('aria-haspopup');
            else button.setAttribute('aria-haspopup', 'dialog');
        }
    }

    // A personal filter only changes row offsets. The workbook, edit history and
    // formula inputs always use the original worksheet coordinates.
    function filterText(row, column) {
        const key = address({ row, column });
        const display = displayedResult(cellDisplay(currentSheet, key), key);
        if (display.numeric && display.format.numberFormat === 'general') return generalNumber(Number(display.raw), 15);
        return formattedValue(display, currentSheet.date1904, appearanceAt(key, row, column)?.numberCode).text;
    }

    function* filterRows({ range, column, header }) {
        for (let row = range.top + Number(header); row <= range.bottom; row++) {
            if (rowsAt100[row] !== rowsAt100[row + 1]) yield { row, value: filterText(row, column) };
        }
    }

    function refreshFilter() {
        if (!filterView || edit) return;
        const { hidden, selected, column } = filterView;
        const next = new Set();
        let total = 0;
        for (const { row, value } of filterRows(filterView)) {
            total++;
            if (!selected.has(value)) next.add(row);
        }
        filterClear.firstElementChild.textContent = 'Filter view · ' + columnName(column) + ' · ' + (total - next.size) + ' of ' + total;
        if (hidden && hidden.size === next.size && [...next].every(row => hidden.has(row))) return;
        filterView.hidden = next;
        redrawFilteredRows();
    }

    function redrawFilteredRows() {
        cancelFillDrag();
        pasteTextTarget = undefined;
        const scroll = grid.scrollTop;
        const first = indexAt(rowOffsets, scroll + topOf(frozenRows));
        const inset = scroll + topOf(frozenRows) - topOf(first);
        const previous = active;
        sizeSheet();
        if (scroll) grid.scrollTop = Math.max(0, topOf(first) - topOf(frozenRows) + Math.min(inset, heightOf(first)));
        if (filterView?.hidden.has(active.row)) {
            const below = axisStep(rowOffsets, active.row, 1);
            const row = below !== null && below <= filterView.range.bottom ? below : axisStep(rowOffsets, active.row, -1);
            if (row !== null && row >= filterView.range.top) active = end = { row, column: active.column };
        }
        reconcileSelection();
        indexMatches();
        renderSelection(true);
        if (previous !== active && hasVisibleSelection()) reveal(active, true);
        else renderGrid(true);
        updateValueBar();
    }

    function clearFilter() {
        if (!filterView || applyingStructure || !finishEdit()) return;
        filterView = undefined;
        if (filterDialog.open) filterDialog.close();
        setNotice();
        redrawFilteredRows();
        grid.focus({ preventScroll: true });
    }

    const filterArrowWidth = 18;

    function hasFilterArrow(row, column) {
        const range = currentSheet.autoFilter;
        return range && row === range.top && column >= range.left && column <= range.right;
    }

    function filterArrow(column) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'filter-arrow';
        button.tabIndex = -1;
        button.title = 'Filter column ' + columnName(column) + ' only for you (Alt+↓)';
        button.setAttribute('aria-label', button.title);
        button.setAttribute('aria-haspopup', 'dialog');
        button.setAttribute('aria-controls', filterDialog.id);
        button.setAttribute('aria-keyshortcuts', 'Alt+ArrowDown');
        // Leave the selection and any linked header alone when opening a private view.
        button.addEventListener('pointerdown', event => event.stopPropagation());
        button.addEventListener('mousedown', event => {
            event.preventDefault();
            event.stopPropagation();
        });
        button.addEventListener('dblclick', event => event.stopPropagation());
        button.addEventListener('click', event => {
            event.stopPropagation();
            openFilter(button, column);
        });
        return button;
    }

    function openFilter(anchor = filterButton, column = active.column) {
        const sheet = currentSheet;
        if (filterButton.disabled || worksheetDialogOpen() || !finishEdit() || !filterView && !hasVisibleSelection()) return;
        if (sheet !== currentSheet) return;
        let range = bounds();
        let header = true;
        const saved = currentSheet.autoFilter;
        if (anchor !== filterButton) {
            range = saved;
        } else if (filterView) {
            ({ range, header } = filterView);
            column = filterView.column;
        } else if (range.top === range.bottom && range.left === range.right) {
            const table = tableAt(active);
            if (saved && conditionalRangeContains(saved, active.row, active.column)) {
                range = saved;
            } else if (table) {
                range = gridBounds(table.range);
                header = table.header;
            } else {
                range = dataRegion(active);
            }
        }
        if (range.top === range.bottom) {
            setNotice('For a filter view, select at least two rows or a cell inside a table or data range.');
            return;
        }
        if (rangeHasMerges(currentSheet, range) || currentSheet.merges.some(merge =>
            merge.anchor.row !== merge.bottom && merge.anchor.row <= range.bottom && merge.bottom >= range.top)) {
            setNotice('Filter view cannot hide rows that cross merged cells. Select a range without merged cells.');
            return;
        }
        setNotice();
        filterDraft = { range, header, column };
        element('filter-range').textContent = rangeLabel(range);
        element('filter-reset').hidden = !filterView;
        filterHeader.checked = header;
        const savedRange = saved && header && rangeLabel(range) === rangeLabel(saved);
        element('filter-saved').hidden = !savedRange;
        filterHeader.closest('label').hidden = Boolean(savedRange);
        filterColumn.replaceChildren();
        for (let column = range.left; column <= range.right; column++) {
            if (widthOf(column)) filterColumn.add(new Option(columnName(column), String(column)));
        }
        filterColumn.value = String(filterDraft.column);
        loadFilterValues();
        window.CellBridgePanel.open(filterDialog, anchor);
        filterSearch.focus({ preventScroll: true });
    }

    function loadFilterValues() {
        const { range } = filterDraft;
        const column = Number(filterColumn.value);
        const header = filterHeader.checked;
        for (const option of filterColumn.options) {
            const title = header && rowsAt100[range.top] !== rowsAt100[range.top + 1]
                ? filterText(range.top, Number(option.value)) : '';
            option.textContent = columnName(Number(option.value)) + (title ? ' · ' + title : '');
        }
        const counts = new Map();
        for (const { value } of filterRows({ range, column, header })) counts.set(value, (counts.get(value) ?? 0) + 1);
        const values = [...counts.keys()].sort(textOrder.compare);
        const selected = filterView?.column === column && filterView.header === header &&
            rangeLabel(filterView.range) === rangeLabel(range)
            ? new Set(values.filter(value => filterView.selected.has(value))) : new Set(values);
        filterSearch.value = '';
        Object.assign(filterDraft, { column, header, counts, values, matches: values, selected });
        renderFilterValues();
    }

    const filterPageSize = 100;
    const filterLabel = value => value || '(Blanks)';

    function renderFilterValues(page = 0) {
        const { matches, selected, counts } = filterDraft;
        const start = page * filterPageSize;
        const stop = Math.min(start + filterPageSize, matches.length);
        filterDraft.page = page;
        filterValues.replaceChildren();
        if (!matches.length) filterValues.textContent = 'No matching values';
        for (let index = start; index < stop; index++) {
            const value = matches[index];
            const label = document.createElement('label');
            label.className = 'sort-choice';
            const input = document.createElement('input');
            input.type = 'checkbox';
            input.checked = selected.has(value);
            input.addEventListener('change', () => {
                if (input.checked) selected.add(value);
                else selected.delete(value);
                updateFilterCount();
            });
            const caption = document.createElement('span');
            caption.textContent = caption.title = filterLabel(value);
            if (!value) caption.style.fontStyle = 'italic';
            const count = document.createElement('small');
            count.textContent = counts.get(value);
            count.setAttribute('aria-hidden', 'true');
            label.append(input, caption, count);
            filterValues.append(label);
        }
        filterValues.scrollTop = 0;
        element('filter-pages').hidden = matches.length <= filterPageSize;
        element('filter-page').textContent = (start + 1) + '–' + stop + ' of ' + matches.length;
        element('filter-previous').disabled = page === 0;
        element('filter-next').disabled = stop === matches.length;
        updateFilterCount();
    }

    function updateFilterCount() {
        const { matches, selected } = filterDraft;
        filterAll.disabled = !matches.length;
        filterAll.checked = matches.length > 0 && selected.size === matches.length;
        filterAll.indeterminate = selected.size > 0 && !filterAll.checked;
        filterAll.nextElementSibling.textContent = filterSearch.value ? 'Select all matches' : 'Select all';
        element('filter-count').textContent = selected.size + ' of ' + matches.length + ' selected';
        element('filter-apply').disabled = !selected.size;
    }

    function canSortSelection(range) {
        if (dragging || submittedChanges || peerRefreshPending || conflictRequiresReload || session.recoveryMessage) return false;
        const tableBody = selectedTableBody(range);
        if (tableBody) return !sortRestriction(tableBody);
        // A sortable body may start after a header. Expanding columns cannot remove a restriction.
        const { top, bottom } = range;
        return !sortRestriction(bottom - top > 1 ? { ...range, top: top + 1 } : range);
    }

    function selectedTableBody({ top, bottom, left, right }) {
        const table = tableAt({ row: top, column: left });
        if (!table) return;
        const { startRow, endRow, startColumn, endColumn } = table.range;
        const firstDataRow = startRow - 1 + Number(table.header);
        if (left === startColumn - 1 && right === endColumn - 1 && bottom === endRow - 1 &&
            (top === startRow - 1 || top === firstDataRow)) return { top: firstDataRow, bottom, left, right };
    }

    function directTableSort(range) {
        const body = selectedTableBody(range);
        if (!body) return;
        // A whole table can still have related data immediately beside it.
        for (let row = range.top; row <= range.bottom; row++) {
            if (range.left > 0 && hasData(row, range.left - 1) ||
                range.right < columnCount - 1 && hasData(row, range.right + 1)) return;
        }
        return body;
    }

    function expandSortRange(range) {
        const { top, bottom, left: first, right: last } = range;
        if (last - first + 1 === columnCount || (bottom - top) * (last - first + 1) > sortScanLimit) return range;
        const populated = new Set();
        for (const { key, column } of populatedPositions({ top, bottom, left: 0, right: columnCount - 1 })) {
            const entry = entryAt(currentSheet, key);
            if (!isBlankEntry(entry) || hasFormulaOutput(currentSheet.cells.get(key))) populated.add(column);
        }
        let { left, right } = range;
        for (const { range: table } of currentSheet.layout?.tables ?? []) {
            if (table.startRow <= bottom + 1 && table.endRow >= top + 1 &&
                table.startColumn <= range.right + 1 && table.endColumn >= range.left + 1) {
                left = Math.min(left, table.startColumn - 1);
                right = Math.max(right, Math.min(columnCount, table.endColumn) - 1);
            }
        }
        while (populated.has(left - 1)) left--;
        while (populated.has(right + 1)) right++;
        return { top, bottom, left, right };
    }

    function sortSelection(direction) {
        if (sortAscending.disabled || worksheetDialogOpen() || !finishSelectionEdit()) return;
        const range = bounds();
        if (!canEditSelection() || !canSortSelection(range)) return;
        const body = directTableSort(range);
        if (body) {
            sortRows(body, direction, active.column, true, setNotice);
            grid.focus({ preventScroll: true });
            return;
        }
        const expanded = expandSortRange(range);
        const expandedLabel = rangeLabel(expanded);
        const selectedLabel = rangeLabel(range);
        sortTarget = { ...panelSelection(), range, expanded, direction, keyColumn: active.column };
        sortForm.reset();
        sortScope.hidden = expandedLabel === selectedLabel;
        sortDialog.setAttribute('aria-describedby', sortScope.hidden ? 'sort-key' : 'sort-key sort-warning');
        const table = tableAt({ row: range.top, column: active.column });
        sortHeader.checked = Boolean(table?.header && table.range.startRow === range.top + 1);
        sortHeader.disabled = sortHeader.checked;
        element('sort-heading').textContent = direction === 1 ? 'Sort ascending' : 'Sort descending';
        element('sort-key').textContent = 'Column ' + columnName(active.column) + ' is the sort key. Selected range ' + selectedLabel +
            '. Only values move. Formatting stays in place.';
        element('sort-expanded-range').textContent = 'Expand selection to ' + expandedLabel;
        element('sort-selection-range').textContent = 'Sort only ' + selectedLabel;
        setNotice();
        configureSort();
        const header = sortHeader.checked;
        window.CellBridgePanel.open(sortDialog, direction === 1 ? sortAscending : sortDescending, {
            keepOpen: () => sortHeader.checked !== header || sortForm.elements.scope.value !== 'expanded'
        });
        const firstControl = sortScope.hidden ? (sortHeader.disabled ? sortApply : sortHeader) : sortScope.querySelector('input:checked');
        firstControl.focus({ preventScroll: true });
    }

    function sortBody() {
        const selected = sortForm.elements.scope.value === 'selection';
        const range = selected ? sortTarget.range : sortTarget.expanded;
        return { ...range, top: range.top + Number(sortHeader.checked) };
    }

    function rangeHasMerges(worksheet, { top, bottom, left, right }) {
        return worksheet.merges.some(merge => merge.anchor.row <= bottom && merge.bottom >= top &&
            merge.anchor.column <= right && merge.right >= left);
    }

    function sortRestriction(range) {
        const { top, bottom, left, right } = range;
        if (top >= bottom) return 'Select at least two data rows to sort.';
        if ((bottom - top + 1) * (right - left + 1) > sortScanLimit) return 'Select a smaller range to sort.';
        if (rangeHasMerges(currentSheet, range)) return 'The range contains merged cells.';
        if (containsValidation(range)) return 'The range contains validated inputs.';
        for (let column = left; column <= right; column++) {
            if (!widthOf(column)) return 'Column ' + columnName(column) + ' is hidden.';
        }
        const drafts = pending.get(currentSheet.name);
        for (let row = top; row <= bottom; row++) {
            if (!heightOf(row)) return 'Row ' + (row + 1) + ' is hidden.';
            for (let column = left; column <= right; column++) {
                const cellAddress = address({ row, column });
                const cell = currentSheet.cells.get(cellAddress);
                const draft = drafts?.get(cellAddress);
                if (readOnlyCell(currentSheet, cellAddress)) return cellAddress + ' is read-only.';
                if (draft?.formula || (hasFormulaOutput(cell) && (!draft || sameValue(draft, originalEntry(currentSheet, cellAddress))))) {
                    return cellAddress + ' contains a formula or a formula result.';
                }
            }
        }
        return '';
    }

    function showSortMessage(message) {
        sortMessage.textContent = message;
        sortMessage.hidden = !message;
    }

    function configureSort() {
        if (!sortTarget) return;
        const reason = panelReview(sortTarget) || (!canEditSelection() || conflictRequiresReload || session.recoveryMessage
            ? 'The worksheet changed. Close this panel and review the selection.'
            : sortRestriction(sortBody()));
        sortApply.disabled = Boolean(reason);
        showSortMessage(reason);
    }

    function applySort(event) {
        event.preventDefault();
        if (!sortDialog.open) return;
        configureSort();
        if (sortApply.disabled) return;
        const { direction, keyColumn } = sortTarget;
        const expand = sortForm.elements.scope.value !== 'selection';
        if (sortRows(sortBody(), direction, keyColumn, expand, showSortMessage)) sortDialog.close();
    }

    function sortRows(body, direction, keyColumn, expand, report) {
        const { top, bottom, left, right } = body;
        const keys = [];
        for (let row = top; row <= bottom; row++) {
            const cellAddress = address({ row, column: keyColumn });
            const entry = entryAt(currentSheet, cellAddress);
            const { value, numeric } = entry;
            if (numeric && !Number.isFinite(Number(value))) {
                report(numberPrecisionMessage(cellAddress));
                return false;
            }
            keys.push({ row, key: numeric ? Number(value) : isBlankEntry(entry) ? null : value });
        }
        keys.sort(({ key: a }, { key: b }) => {
            if (a === null || b === null) return Number(a === null) - Number(b === null);
            if (typeof a === 'number' && typeof b === 'number') return direction * (a - b);
            if (typeof a !== typeof b) return direction * (typeof a === 'number' ? -1 : 1);
            return direction * textOrder.compare(a, b);
        });
        setNotice();
        const sortRange = { ...body, sheet: currentSheet.name,
            checkLeft: expand && left > 0, checkRight: expand && right < columnCount - 1 };
        if (record(sortChanges(keys, top, left, right), sortRange)) return true;
        report(notice);
        return false;
    }

    function* sortChanges(keys, top, left, right) {
        for (const [offset, { row }] of keys.entries()) {
            if (row === top + offset) continue;
            for (let column = left; column <= right; column++) {
                const { value, formula, numeric, literalType } = entryAt(currentSheet, address({ row, column }));
                yield { address: address({ row: top + offset, column }), entry: { value, formula, numeric, literalType } };
            }
        }
    }

    function showReplace(show) {
        replaceRow.hidden = !show;
        toggleReplace.setAttribute('aria-expanded', show);
        toggleReplace.title = show ? 'Hide replace options' : 'Show replace options (Ctrl + H)';
        toggleReplace.setAttribute('aria-label', toggleReplace.title);
    }

    function openFind(replace = false) {
        if (!currentSheet || !finishEdit()) return;
        findBar.hidden = false;
        findButton.setAttribute('aria-expanded', 'true');
        showReplace(replace && !readOnlySheet(currentSheet));
        indexMatches();
        findCell(1, true);
        findText.focus();
        findText.select();
    }

    function closeFind() {
        findBar.hidden = true;
        findButton.setAttribute('aria-expanded', 'false');
        updateMatchHighlights([]);
        grid.focus({ preventScroll: true });
    }

    const atIndex = index => ({ row: Math.floor(index / columnCount), column: index % columnCount });
    const findPattern = flags => new RegExp(findText.value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), flags);

    function updateMatchHighlights(indexes) {
        const next = new Map();
        indexes.forEach((index, ordinal) => next.set(index, ordinal + 1));
        for (const [row, { cells }] of renderedRows) {
            for (const [column, cell] of cells) {
                const index = positionIndex({ row, column });
                if (matches.has(index) !== next.has(index)) cell.classList.toggle('match', next.has(index));
            }
        }
        matches = next;
        matchIndexes = indexes;
    }

    function indexMatches(clearReplaceResult = true) {
        if (clearReplaceResult) replaceResult.textContent = '';
        if (findBar.hidden || !currentSheet || !findText.value) {
            updateMatchHighlights([]);
            return;
        }
        const pattern = findPattern('iu');
        // Empty cells outside these two maps cannot match a nonempty query.
        const candidates = new Set(currentSheet.cells.keys());
        for (const key of pending.get(currentSheet.name)?.keys() ?? []) candidates.add(key);
        const found = [];
        for (const key of candidates) {
            const position = parseAddress(key);
            if (!position) continue;
            const display = cellDisplay(currentSheet, key);
            const matchesValue = pattern.test(entryAt(currentSheet, key).value) || pattern.test(display.raw) ||
                pattern.test(formattedValue(display, currentSheet.date1904,
                    appearanceAt(key, position.row, position.column)?.numberCode).text);
            if (matchesValue && cellVisible(position)) found.push(positionIndex(position));
        }
        updateMatchHighlights(found.sort((a, b) => a - b));
    }

    function updateFindControls() {
        if (findBar.hidden) return;
        const ordinal = matches.get(positionIndex(active));
        findPrevious.disabled = findNext.disabled = !matches.size;
        findResult.textContent = !findText.value ? '' : !matches.size ? 'No matches'
            : ordinal ? ordinal + ' of ' + matches.size : matches.size + ' found';
        toggleReplace.disabled = readOnlySheet(currentSheet);
        if (toggleReplace.disabled) showReplace(false);
        replaceAll.disabled = !matches.size || toggleReplace.disabled || !hasVisibleSelection();
        const key = address(active);
        replaceButton.disabled = replaceAll.disabled || !ordinal || readOnlyCell(currentSheet, key) || entryAt(currentSheet, key).formula;
    }

    function findCell(direction, includeActive = false) {
        if (!currentSheet || !finishEdit()) return;
        if (!matches.size) {
            updateFindControls();
            return;
        }
        const start = positionIndex(active);
        const threshold = start + Number(direction > 0 ? !includeActive : includeActive);
        let low = 0;
        let high = matchIndexes.length;
        while (low < high) {
            const middle = Math.floor((low + high) / 2);
            if (matchIndexes[middle] < threshold) low = middle + 1;
            else high = middle;
        }
        const offset = direction > 0 ? low % matchIndexes.length : (low + matchIndexes.length - 1) % matchIndexes.length;
        select(atIndex(matchIndexes[offset]));
    }

    function replaceMatches(all) {
        if (!currentSheet || readOnlySheet(currentSheet) || !finishSelectionEdit() || !matches.size) return;
        const pattern = findPattern('giu');
        const replacement = replaceText.value;
        const changes = [];
        let skipped = 0;
        let characters = 0;
        for (const index of all ? matchIndexes : [positionIndex(active)]) {
            const key = address(atIndex(index));
            const entry = entryAt(currentSheet, key);
            if (readOnlyCell(currentSheet, key) || entry.formula) {
                skipped++;
                continue;
            }
            // Check growth before allocating a potentially large repeated replacement.
            const count = entry.value.match(pattern)?.length ?? 0;
            const length = entry.value.length + count * (replacement.length - findText.value.length);
            if (length > cellLengthLimit) {
                setNotice('Replacement would exceed 32,767 characters in ' + key + '. Nothing was replaced.');
                return;
            }
            const value = entry.value.replace(pattern, () => replacement);
            if (value === entry.value) continue;
            const next = { value, formula: false, numeric: (entry.numeric || !isEditedNumber(entry.value)) &&
                inputIsNumber(currentSheet, key, value) };
            if (!sameValue(next, originalEntry(currentSheet, key))) characters += value.length;
            if (characters > requestLimit) {
                setNotice('This replacement is too large for one save. Replace fewer cells.');
                return;
            }
            changes.push({ address: key, entry: next });
            if (changes.length > 2 * changeLimit) {
                setNotice(requestLimitMessage);
                return;
            }
        }
        setNotice();
        if (!record(changes)) return;
        if (!all) findCell(1);
        replaceResult.textContent = 'Changed ' + changes.length + (changes.length === 1 ? ' cell.' : ' cells.') +
            (skipped ? ' Skipped ' + skipped + '.' : '');
    }

    function showFunctionPanel(event) {
        if (event.key !== 'F3' || !event.shiftKey || event.ctrlKey || event.altKey || event.metaKey ||
            event.isComposing || functionButton.disabled) return false;
        event.preventDefault();
        if (!event.repeat) formulaHelp.togglePanel(true);
        return true;
    }

    grid.addEventListener('keydown', event => {
        if (event.target !== grid || event.isComposing || !currentSheet || showFunctionPanel(event)) return;
        if (event.key === 'Escape' && worksheetDialogOpen()) return;
        if (fillDrag) {
            cancelFillDrag();
            if (event.key === 'Escape') {
                event.preventDefault();
                return;
            }
        }
        finishDrag();
        const { key, shiftKey } = event;
        if (isContextMenuKey(event)) {
            openCellContextMenu(renderedCell(active) ?? grid, event);
            return;
        }
        const shortcut = (event.ctrlKey || event.metaKey) && !event.getModifierState('AltGraph');
        if (shortcut) {
            const linkKey = window.CellBridgeCommands?.isLinkShortcut(event) ??
                (key.toLowerCase() === 'k' && !event.altKey && !shiftKey);
            if (linkKey && !hyperlinkButton.disabled) {
                event.preventDefault();
                if (!event.repeat) openStructure('setHyperlink');
            } else if (key.toLowerCase() === 'z' || key.toLowerCase() === 'y') {
                event.preventDefault();
                applyHistory(key.toLowerCase() === 'z' && !shiftKey);
            } else if (['b', 'i', 'u'].includes(key.toLowerCase())) {
                event.preventDefault();
                const property = { b: 'bold', i: 'italic', u: 'underline' }[key.toLowerCase()];
                toggleFormat(property, formatToggles[property]);
            } else if (key === 'Home' || key === 'End' || (event.ctrlKey && !event.altKey && Object.hasOwn(arrows, key))) {
                event.preventDefault();
                if (finishEdit()) navigate(key, shiftKey, true);
            } else if (event.ctrlKey && !event.altKey && !shiftKey && ['d', 'r'].includes(key.toLowerCase())) {
                const down = key.toLowerCase() === 'd';
                if (!(down ? fillDown : fillRight).disabled && !worksheetDialogOpen()) {
                    event.preventDefault();
                    fillSelection(down);
                }
            } else if (key.toLowerCase() === 'g') {
                event.preventDefault();
                nameBox.focus();
            }
            return;
        }
        if (event.altKey && !event.getModifierState('AltGraph')) {
            const arrow = key === 'ArrowDown' && renderedCell(active)?.querySelector('.filter-arrow');
            if (arrow) {
                event.preventDefault();
                if (!event.repeat) openFilter(arrow, active.column);
            } else if (key === 'ArrowDown' && !cellChoices.hidden) {
                event.preventDefault();
                reveal(active);
                positionCellChoices();
                cellChoices.focus({ preventScroll: true });
                cellChoices.showPicker?.();
            }
            return;
        }
        if (key === 'Enter' && !shiftKey && !extending && hasVisibleSelection() && active.row === end.row && active.column === end.column) {
            const link = currentSheet.internalLinks.get(address(active));
            if (link) {
                event.preventDefault();
                if (!event.repeat) followInternalLink(link);
                return;
            }
        }
        if (key === 'Tab' && (leaveGrid || (inputColumns ? nextInput.disabled :
            !hasVisibleSelection() && !nearestVisiblePosition(active)))) {
            leaveGrid = false;
            return;
        }
        leaveGrid = key === 'Escape';
        if (key === 'F2' && shiftKey) {
            event.preventDefault();
            if (!event.repeat && !noteButton.disabled) openStructure('setNote');
        } else if (key === 'Escape') {
            event.preventDefault();
            finishEdit(true);
            select(active);
        } else if (Object.hasOwn(arrows, key) || ['Enter', 'Tab', 'Home', 'End', 'PageUp', 'PageDown'].includes(key)) {
            event.preventDefault();
            if (finishEdit()) navigate(key, shiftKey);
        } else if (key === 'Delete' || key === 'Backspace') {
            event.preventDefault();
            clearSelectionContents();
        } else if (key === 'F2' || [...key].length === 1) {
            event.preventDefault();
            if (finishEdit()) beginEdit(editor, key === 'F2' ? undefined : key);
        }
    });

    function clearSelectionContents() {
        if (readOnlySheet(currentSheet) || !finishSelectionEdit()) return;
        const result = { skipped: 0 };
        if (record(clearChanges(result))) reportSkipped(result.skipped);
    }

    function* clearChanges(result) {
        for (const { key, row, column } of populatedPositions(bounds())) {
            if (!cellVisible({ row, column })) continue;
            if (readOnlyCell(currentSheet, key)) {
                result.skipped++;
                continue;
            }
            yield { address: key, entry: { value: '', formula: false } };
        }
    }

    function quoteTsv(value) {
        return /[\t\r\n"]/.test(value) ? '"' + value.replaceAll('"', '""') + '"' : value;
    }

    function parseTsv(text, keepTrailingRow) {
        const result = [[]];
        let index = 0;
        // A quoted field may contain tabs and newlines. A bare quote is ordinary text.
        const field = /"((?:[^"]|"")*)"(?=[\t\r\n]|$)|([^\t\r\n]*)/y;
        while (true) {
            field.lastIndex = index;
            const match = field.exec(text);
            const row = result.at(-1);
            row.push(match[1] === undefined ? match[2] : match[1].replaceAll('""', '"'));
            if (row.length > columnCount || result.length > rowCount) return null;
            index = field.lastIndex;
            if (index >= text.length) return result;
            if (text[index] === '\t') {
                index++;
                continue;
            }
            index += text[index] === '\r' && text[index + 1] === '\n' ? 2 : 1;
            if (index >= text.length && !keepTrailingRow) return result;
            result.push([]);
        }
    }

    function clipboardCell({ value, format }) {
        const style = [];
        if (format.bold) style.push('font-weight:bold');
        if (format.italic) style.push('font-style:italic');
        if (format.underline || format.strike) style.push('text-decoration:' + decoration(format));
        if (format.wrap) style.push('white-space:pre-wrap');
        if (format.horizontal !== 'general') style.push('text-align:' + format.horizontal);
        if (format.vertical !== 'bottom') style.push('vertical-align:' + (format.vertical === 'center' ? 'middle' : 'top'));
        if (format.fontSize) style.push('font-size:' + format.fontSize + 'pt');
        if (format.fontName && validFontName(format.fontName))
            style.push("font-family:'" + format.fontName.replaceAll('&', '&amp;').replaceAll("'", "\\'") + "'");
        if (hexColor.test(format.color)) style.push('color:' + format.color);
        if (hexColor.test(format.fill)) style.push('background-color:' + format.fill);
        const text = value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
            .replace(/\r\n?|\n/g, '<br>');
        return `<td${style.length ? ' style="' + style.join(';') + '"' : ''}>${text}</td>`;
    }

    function copiedResult(display) {
        const { raw: value, rawType, numeric, resultState } = display;
        // A preview can paint the previous result while a new calculation is pending.
        // Never substitute that value, the stored formula or an unverified workbook cache.
        if ((resultState && resultState !== 'fixed') || rawType === 'formula' || value.length > cellLengthLimit) return;
        return { value, formula: false, numeric, literalType: numeric ? 'number'
            : rawType === 'text' && value === '' ? 'string' : undefined };
    }

    function selectionClipboardData(clipboard) {
        const { top, bottom, left, right } = bounds();
        const matrix = [];
        const sourceRows = [];
        const formulas = new Set();
        const results = new Map();
        const literals = new Map();
        const formats = [];
        const width = right - left + 1;
        const token = clipboard && crypto.getRandomValues(new Uint32Array(4)).join('-');
        // Some browsers keep only standard clipboard types. Offer an HTML table for normal-sized copies.
        let html = token && width * (bottom - top + 1) <= changeLimit ? `<table data-cellbridge-range="${token}">` : '';
        for (let row = top; row <= bottom; row++) {
            if (filterView && !heightOf(row)) continue;
            sourceRows.push(row);
            const line = [];
            if (html) html += '<tr>';
            for (let column = left; column <= right; column++) {
                const key = address({ row, column });
                const entry = entryAt(currentSheet, key);
                const offset = matrix.length * width + column - left;
                if (entry.formula || hasFormulaOutput(currentSheet.cells.get(key))) {
                    const display = cellDisplay(currentSheet, key);
                    if (display.formulaOutput) results.set(offset, copiedResult(display));
                }
                if (entry.formula) formulas.add(offset);
                else if (entry.numeric || entry.literalType || isEditedNumber(entry.value))
                    literals.set(offset, { numeric: entry.numeric, literalType: entry.literalType });
                formats.push(entry.format);
                line.push(quoteTsv(entry.value));
                if (html) {
                    html += clipboardCell(entry);
                    if (html.length > requestLimit) html = '';
                }
            }
            if (html) html += '</tr>';
            matrix.push(line.join('\t'));
        }
        const text = matrix.join('\r\n');
        if (clipboard) {
            clipboard.setData('text/plain', text);
            if (html) clipboard.setData('text/html', html + '</table>');
            clipboard.setData(workbookClipboardType, token);
        }
        const source = currentSheet.name + '!' + rangeAddress({ row: top, column: left }, { row: bottom, column: right });
        return { text, token, sourceRows, left, formulas, results, literals, formats, source };
    }

    function gridClipboardTarget(event) {
        // Firefox dispatches native clipboard events on body for a focused non-editable grid.
        return event.target === grid || (event.target === document.body && document.activeElement === grid &&
            document.getSelection()?.isCollapsed);
    }

    function rememberCopy(snapshot) {
        copiedRange = snapshot;
        pasteTextTarget = undefined;
        updateClipboardControls();
    }

    function canPasteSelection() {
        return (!edit || edit.sheet === currentSheet?.name) && hasVisibleSelection() && !readOnlySheet(currentSheet) && !peerRefreshPending &&
            !conflictRequiresReload && !session.recoveryMessage && !applyingStructure && !worksheetDialogOpen() &&
            !dragging && !fillDrag && !axisResize && !selectedChart;
    }

    function updateClipboardControls() {
        copyCellsButton.disabled = !hasVisibleSelection() || applyingStructure || Boolean(selectedChart) ||
            Boolean(edit && edit.sheet !== currentSheet.name);
        pasteToolsButton.disabled = pasteTextButton.disabled = !canPasteSelection();
        for (const [mode, button] of Object.entries(pasteButtons)) {
            button.disabled = pasteToolsButton.disabled || !copiedRange ||
                mode === 'formatting' && containsValidation(bounds());
            button.title = copiedRange ? button.textContent + ' from ' + copiedRange.source : 'Copy cells in this workbook first';
        }
        const source = copiedRange?.source ?? 'Copy cells in this workbook first';
        if (element('paste-source').textContent !== source) element('paste-source').textContent = source;
    }

    document.addEventListener('cut', () => rememberCopy());
    document.addEventListener('copy', event => {
        if (!gridClipboardTarget(event) || !currentSheet || !event.clipboardData || !hasVisibleSelection()) {
            rememberCopy();
            return;
        }
        rememberCopy(selectionClipboardData(event.clipboardData));
        event.preventDefault();
    });

    async function copySelection() {
        if (copyCellsButton.disabled || !finishSelectionEdit()) return;
        grid.focus({ preventScroll: true });
        // The native copy event can carry the same workbook metadata as Ctrl+C.
        let handled = false;
        const checkCopy = event => { handled = gridClipboardTarget(event) && event.defaultPrevented; };
        document.addEventListener('copy', checkCopy);
        try {
            if (document.execCommand?.('copy') && handled) return;
        } catch {
            // Some browsers only allow writes through the Clipboard API.
        } finally {
            document.removeEventListener('copy', checkCopy);
        }
        // Keep an explicit in-workbook paste available even without system clipboard access.
        rememberCopy(selectionClipboardData());
        try {
            await navigator.clipboard.writeText(copiedRange.text);
        } catch {
            setNotice('Use Paste copied cells here, or Ctrl+C or Command+C to copy to the system clipboard.');
        }
    }

    function pasteCopiedCells(mode) {
        if (!copiedRange || !canPasteSelection() || !finishSelectionEdit()) return;
        const { top, left } = bounds();
        pasteTextTarget = undefined;
        pasteClipboardText(top, left, copiedRange.text, copiedRange, mode);
    }

    async function pasteSelectionText() {
        if (!canPasteSelection() || !finishSelectionEdit()) return;
        const target = { worksheet: currentSheet, version: workbook.version, pending };
        pasteTextTarget = target;
        const { top, left } = bounds();
        let text;
        let blocked = false;
        try {
            text = await navigator.clipboard.readText();
        } catch {
            blocked = true;
        }
        if (pasteTextTarget !== target) return;
        pasteTextTarget = undefined;
        if (currentSheet !== target.worksheet || workbook.version !== target.version || pending !== target.pending ||
            !canPasteSelection() || edit || top !== bounds().top || left !== bounds().left) return;
        if (blocked) {
            setNotice('Clipboard access is unavailable. Use Ctrl+V or Command+V to paste.');
        } else if (typeof text !== 'string' || text.length === 0) {
            setNotice('The clipboard has no text to paste.');
        } else {
            if (copiedRange && text !== copiedRange.text) rememberCopy();
            pasteClipboardText(top, left, text);
        }
    }

    document.addEventListener('paste', event => {
        if (!gridClipboardTarget(event)) {
            rememberCopy();
            return;
        }
        if (readOnlySheet(currentSheet) || !event.clipboardData || applyingStructure) return;
        const text = event.clipboardData.getData('text/plain');
        const token = event.clipboardData.getData(workbookClipboardType);
        // Never import clipboard markup. Match the current copy and read formats only from its local snapshot.
        const sameCopy = copiedRange?.token &&
            (text === copiedRange.text || text.replaceAll('\r\n', '\n') === copiedRange.text.replaceAll('\r\n', '\n')) &&
            (token ? token === copiedRange.token : event.clipboardData.getData('text/html')
                .slice(0, 2048).includes(`data-cellbridge-range="${copiedRange.token}"`));
        if (!sameCopy) {
            rememberCopy();
            if (!event.clipboardData.types.includes('text/plain')) return;
        }
        event.preventDefault();
        pasteTextTarget = undefined;
        const { top, left } = bounds();
        pasteClipboardText(top, left, text, sameCopy ? copiedRange : undefined);
    });

    function pasteClipboardText(top, left, text, copied, mode) {
        const matrix = parseTsv(copied?.text ?? text, Boolean(copied));
        if (!matrix) {
            setNotice('The pasted range must fit within ' + gridRange + '.');
            return;
        }
        applyRange(top, left, matrix, copied, mode);
    }

    function validGridRange({ startRow, startColumn, endRow, endColumn }) {
        return [startRow, startColumn, endRow, endColumn].every(Number.isInteger) &&
            startRow >= 1 && startColumn >= 1 && endRow >= startRow && endColumn >= startColumn &&
            endRow <= rowCount && endColumn <= columnCount;
    }

    function indexTableStyles(layout) {
        const tables = layout?.tables ?? [];
        if (!Array.isArray(tables)) throw new Error('The server returned invalid worksheet tables.');
        return tables.flatMap(table => {
            const { startRow, startColumn, endRow, endColumn } = table?.range ?? {};
            if (![startRow, startColumn, endRow, endColumn].every(Number.isSafeInteger) ||
                startRow < 1 || startColumn < 1 || endRow < startRow || endColumn < startColumn ||
                typeof table.name !== 'string' || !table.name ||
                (table.style != null && typeof table.style !== 'string') ||
                (table.calculatedColumns != null && (!Array.isArray(table.calculatedColumns) ||
                    table.calculatedColumns.some(column => !Number.isInteger(column) || column < startColumn || column > endColumn))) ||
                typeof table.header !== 'boolean' || typeof table.showRowStripes !== 'boolean') {
                throw new Error('The server returned invalid worksheet tables.');
            }
            const style = tableStyles.get(table.style);
            if (!style || startRow > rowCount || startColumn > columnCount) return [];
            const colors = table.themeColors;
            const fill = property => hexColor.test(colors?.[property]) ? colors[property] : style[property] ?? '#FFFFFF';
            return [{
                top: startRow - 1, left: startColumn - 1,
                bottom: Math.min(endRow, rowCount) - 1, right: Math.min(endColumn, columnCount) - 1,
                header: table.header ? { fill: fill('header'), color: style.text ?? '#FFFFFF' } : undefined,
                stripe: table.showRowStripes ? { fill: fill('stripe') } : undefined,
                body: { fill: fill('body') }
            }];
        });
    }

    function validValidationBound(text, decimal) {
        return typeof text === 'string' && text.length <= 32 && !text.endsWith('\n') &&
            (decimal ? isEditedNumber(text) : /^[+-]?\d+$/.test(text) && Math.abs(Number(text)) <= 999999999999999);
    }

    function validNumericValidation(rule) {
        const decimal = rule.type === 'decimal' || rule.decimal;
        const operator = rule.operator ?? 'between';
        if (!Object.hasOwn(validationOperators, operator) || rule.literalList || rule.type === 'list') return false;
        if (rule.formula1 == null && rule.formula2 == null && operator === 'between') {
            return Number.isFinite(rule.minimum) && Number.isFinite(rule.maximum) && rule.minimum <= rule.maximum &&
                (decimal || Number.isSafeInteger(rule.minimum) && Number.isSafeInteger(rule.maximum));
        }
        return validValidationBound(rule.formula1, decimal) && (twoValidationBounds(operator)
            ? validValidationBound(rule.formula2, decimal) && Number(rule.formula1) <= Number(rule.formula2)
            : rule.formula2 == null);
    }

    function indexValidations(layout) {
        const rules = layout?.validations ?? [];
        if (!Array.isArray(rules) || rules.length > 64 ||
            rules.some(rule => !rule || !Array.isArray(rule.ranges) || !rule.ranges.length ||
                rule.ranges.some(range => !range || !validGridRange(range)) ||
                typeof rule.allowBlank !== 'boolean' ||
                [rule.literalList, rule.decimal, rule.editable].some(flag => flag !== undefined && typeof flag !== 'boolean') ||
                [rule.prompt, rule.error, rule.sourceName, rule.operator].some(text => text != null && typeof text !== 'string') ||
                rule.type != null && !['list', 'whole', 'decimal'].includes(rule.type) ||
                (rule.choices != null ? rule.decimal || rule.type != null && rule.type !== 'list' ||
                    !Array.isArray(rule.choices) || !rule.choices.length || rule.choices.length > 256 ||
                    rule.choices.some(choice => typeof choice !== 'string' || !choice.length || choice.length > 256)
                    : !validNumericValidation(rule))) ||
            rules.reduce((count, rule) => count + rule.ranges.length, 0) > 128) {
            throw new Error('The server returned invalid cell validation.');
        }
        return rules;
    }

    function indexColorScale({ minimum, midpoint, maximum }) {
        const stops = midpoint == null ? [minimum, maximum] : [minimum, midpoint, maximum];
        const indexed = [];
        for (const [index, stop] of stops.entries()) {
            if (!stop || typeof stop.color !== 'string' || !hexColor.test(stop.color)) return undefined;
            const { kind, color, value } = stop;
            const valid = kind === 'num' && Number.isFinite(value) ||
                kind === 'min' && index === 0 || kind === 'max' && index === stops.length - 1 ||
                kind === 'percentile' && stops.length === 3 && index === 1 && Number.isFinite(value) && value >= 0 && value <= 100;
            if (!valid) return undefined;
            indexed.push({ kind, color, value, rgb: [1, 3, 5].map(offset => parseInt(color.slice(offset, offset + 2), 16)) });
        }
        return indexed;
    }

    function indexComparison(comparison) {
        if (!comparison || !Number.isFinite(comparison.first)) return undefined;
        const { operator, first, second } = comparison;
        if (operator === 'between' || operator === 'notBetween') {
            return Number.isFinite(second) ? { operator, first, second } : undefined;
        }
        return ['equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual'].includes(operator) &&
            second == null ? { operator, first } : undefined;
    }

    function indexConditionalFormats(layout) {
        const source = layout?.conditionalFormats;
        if (!Array.isArray(source) || source.length === 0 || source.length > 64) return undefined;
        const ordered = source.filter(rule => rule?.range && validGridRange(rule.range) &&
            Number.isInteger(rule.priority) && rule.priority > 0 && rule.priority < 0xffffffff)
            .sort((a, b) => a.priority - b.priority);
        const rules = [];
        const rangeRules = [];
        const editable = [];
        let remainingBarCells = 4096;
        let remainingScaleCells = 4096;
        for (const [index, rule] of ordered.entries()) {
            const { startRow, startColumn, endRow, endColumn } = rule.range;
            const position = { top: startRow - 1, left: startColumn - 1, bottom: endRow - 1, right: endColumn - 1,
                stopIfTrue: rule.stopIfTrue === true };
            const area = (endRow - startRow + 1) * (endColumn - startColumn + 1);
            if (rule.dataBar) {
                const { color, minLength, maxLength } = rule.dataBar;
                if (area > remainingBarCells || !hexColor.test(color) ||
                    !Number.isInteger(minLength) || !Number.isInteger(maxLength) ||
                    minLength < 0 || maxLength > 100 || minLength > maxLength) continue;
                remainingBarCells -= area;
                const indexed = { ...position, dataBar: { color, minLength, maxLength } };
                rules.push(indexed);
                rangeRules.push(indexed);
            } else if (rule.colorScale) {
                if (area > remainingScaleCells) continue;
                const colorScale = indexColorScale(rule.colorScale);
                if (!colorScale) continue;
                remainingScaleCells -= area;
                const usesRangeValues = colorScale.some(stop => stop.kind !== 'num');
                const indexed = { ...position, colorScale, usesRangeValues };
                rules.push(indexed);
                if (usesRangeValues) rangeRules.push(indexed);
            } else {
                const text = typeof rule.text === 'string' && rule.text.length > 0 && rule.text.length <= 512
                    ? rule.text.toLowerCase() : undefined;
                const comparison = indexComparison(rule.comparison);
                if (!text && !comparison) continue;
                rules.push({ ...position, text, comparison,
                    fill: hexColor.test(rule.fill) ? rule.fill : undefined,
                    color: hexColor.test(rule.color) ? rule.color : undefined,
                    bold: typeof rule.bold === 'boolean' ? rule.bold : undefined,
                    italic: typeof rule.italic === 'boolean' ? rule.italic : undefined });
            }
            // Keep the original text case and scale stop names for authoring.
            if (rule.editable === true && rule.priority !== ordered[index - 1]?.priority && rule.priority !== ordered[index + 1]?.priority)
                editable.push({ ...rule, range: rangeLabel(position), ...position });
        }
        return rules.length ? { rules, rangeRules, editable } : undefined;
    }

    function gridBounds({ startRow, startColumn, endRow, endColumn }) {
        return { top: startRow - 1, left: startColumn - 1, bottom: endRow - 1, right: endColumn - 1 };
    }

    function indexRanges(ranges, description) {
        if (!Array.isArray(ranges) || ranges.some(range => !range || !validGridRange(range)))
            throw new Error('The server returned invalid ' + description + ' ranges.');
        return ranges.map(gridBounds);
    }

    function isFormatId(id) {
        return Number.isInteger(id) && id >= 0 && id <= 0xffffffff;
    }

    function validFontName(value) {
        return value === '' || typeof value === 'string' && value.length <= 128 && value === value.trim() &&
            /[\p{L}\p{Nd}]/u.test(value) && /^[\p{L}\p{Nd}\p{M} ._'&+@()-]+$/u.test(value);
    }

    function validFontSize(value) {
        return value === 0 || Number.isFinite(value) && value >= 1 && value <= 409;
    }

    function importedBorder(stroke) {
        if (!stroke) return noBorder;
        const { style, color, sourceId, sourceFingerprint } = stroke;
        if (style === 'none') return noBorder;
        if (!Object.hasOwn(borderStrokes, style) || color != null && !hexColor.test(color) ||
            (sourceId != null || sourceFingerprint != null) &&
            (!isFormatId(sourceId) || !fingerprintPattern.test(sourceFingerprint))) return unsupportedBorder;
        return { style, color: color?.toUpperCase(), sourceId: sourceId ?? undefined, sourceFingerprint: sourceFingerprint ?? undefined };
    }

    // Cell format references and appearance IDs are independent. Share the merged
    // immutable format across cells, including blank runs and inherited styles.
    function sheetFormats(layout) {
        const cache = new Map();
        return (format, id = 0) => {
            const style = layout?.appearances?.[id];
            if (!style) return format;
            if (!cache.has(id)) cache.set(id, new Map());
            const byFormat = cache.get(id);
            if (!byFormat.has(format)) {
                const editableCode = format.numberFormat === 'custom' && style.numberCodeEditable === true &&
                    validNumberCode(style.numberCode);
                byFormat.set(format, {
                    ...format,
                    numberCode: editableCode ? style.numberCode : undefined,
                    numberFormatId: editableCode && isFormatId(style.numberFormatId) ? style.numberFormatId : format.numberFormatId,
                    indent: Number.isInteger(style.indent) && style.indent >= 0 && style.indent <= 250 ? style.indent : 0,
                    borderTop: importedBorder(style.borderTop),
                    borderRight: importedBorder(style.borderRight),
                    borderBottom: importedBorder(style.borderBottom),
                    borderLeft: importedBorder(style.borderLeft),
                    grouped: (format.numberFormat === 'number' || format.numberFormat === 'percent') &&
                        typeof style.numberCode === 'string' && style.numberCode.startsWith('#,##0') || undefined,
                    underline: style.underline === true, strike: style.strike === true, wrap: style.wrap === true,
                    horizontal: alignmentValues.horizontal.includes(style.horizontal) ? style.horizontal : 'general',
                    vertical: alignmentValues.vertical.includes(style.vertical) ? style.vertical : 'bottom',
                    fontName: typeof style.fontName === 'string' ? style.fontName : '',
                    fontSize: validFontSize(style.fontSize) ? style.fontSize : 0
                });
            }
            return byFormat.get(format);
        };
    }

    function indexFormat(format) {
        if (format == null) return defaultFormat;
        const { bold, italic, color, fill, fillId, fillFingerprint, numberFormat, numberFormatId, decimals, currency } = format;
        const validFillReference = fill === 'unsupported'
            ? isFormatId(fillId) && typeof fillFingerprint === 'string' && fingerprintPattern.test(fillFingerprint)
            : fillId == null && fillFingerprint == null;
        if (typeof format !== 'object' || Array.isArray(format) ||
            (bold != null && typeof bold !== 'boolean') || (italic != null && typeof italic !== 'boolean') ||
            (color != null && (typeof color !== 'string' || !hexColor.test(color))) ||
            (fill != null && fill !== 'none' && fill !== 'unsupported' && (typeof fill !== 'string' || !hexColor.test(fill))) ||
            !validFillReference ||
            (numberFormat != null && !['general', 'number', 'percent', 'currency', 'date', 'custom'].includes(numberFormat)) ||
            (decimals != null && (!decimalPresets.has(numberFormat) || !Number.isInteger(decimals) || decimals < 0 || decimals > 15)) ||
            (currency != null && (numberFormat !== 'currency' || typeof currency !== 'string' || !Object.hasOwn(currencyNames, currency))) ||
            (numberFormatId != null && (!isFormatId(numberFormatId) || numberFormat == null ||
                numberFormat === 'general' || numberFormat === 'custom'))) {
            throw new Error('The server returned invalid cell formatting.');
        }
        return {
            ...defaultFormat,
            bold: bold ?? defaultFormat.bold,
            explicitNotBold: bold === false,
            italic: italic ?? defaultFormat.italic,
            color: color?.toUpperCase() ?? defaultFormat.color,
            hasColor: color != null,
            fill: hexColor.test(fill) ? fill.toUpperCase() : fill ?? defaultFormat.fill,
            fillId: fillId ?? undefined,
            fillFingerprint: fillFingerprint ?? undefined,
            numberFormat: numberFormat ?? defaultFormat.numberFormat,
            decimals: decimals ?? undefined,
            currency: currency ?? undefined,
            numberFormatId: numberFormatId ?? undefined
        };
    }

    function indexAxisFormats(formats, appearances, count, withAppearance) {
        const index = new Map();
        formats ??= {};
        if (typeof formats !== 'object' || Array.isArray(formats)) {
            throw new Error('The server returned invalid row or column formatting.');
        }
        for (const [key, format] of Object.entries(formats)) {
            const position = Number(key);
            if (!/^[1-9]\d*$/.test(key) || position > count || format == null) {
                throw new Error('The server returned invalid row or column formatting.');
            }
            index.set(position - 1, withAppearance(indexFormat(format), appearances?.[key]));
        }
        for (const [key, id] of Object.entries(appearances ?? {})) {
            const position = Number(key);
            if (!index.has(position - 1) && Number.isInteger(position) && position >= 1 && position <= count)
                index.set(position - 1, withAppearance(defaultFormat, id));
        }
        return index;
    }

    function safeWebAddress(value) {
        if (typeof value !== 'string' || value.length > 4096 ||
            /[\\\s\x00-\x1f\x7f-\x9f<>"\u202a-\u202e\u2066-\u2069]|%(?![\da-f]{2})/i.test(value)) return false;
        const authority = /^https?:\/\/([^/?#]+)/i.exec(value)?.[1];
        if (!authority || authority.includes('@')) return false;
        try {
            const url = new URL(value);
            return Boolean(url.hostname && !url.username && !url.password);
        } catch {
            return false;
        }
    }

    function noteError(text) {
        if (text.length > 4096) return 'Use up to 4,096 characters.';
        if (/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ud800-\udfff\ufffe\uffff]/u.test(text))
            return 'Remove unsupported characters from the note.';
        return text.trim() ? '' : 'Enter note text.';
    }

    function indexWorkbook(data) {
        const sheetNames = new Set();
        const namedRanges = new Map();
        let hasPreviewTargets = false;
        let fixedImportedResultCount = 0;
        const indexed = {
            ...data,
            sheets: data.sheets.map(worksheet => {
                if (!worksheet.name || sheetNames.has(worksheet.name) || typeof worksheet.readOnly !== 'boolean' ||
                    (worksheet.date1904 != null && typeof worksheet.date1904 !== 'boolean')) {
                    throw new Error('The server returned an invalid worksheet.');
                }
                sheetNames.add(worksheet.name);
                for (const local of [false, true]) {
                    const ranges = local ? worksheet.layout?.localNamedRanges : worksheet.layout?.namedRanges;
                    for (const [name, range] of Object.entries(ranges ?? {})) {
                        if (typeof range !== 'string') continue;
                        const cells = range.split(':').map(parseAddress);
                        if (cells.length > 2 || cells.some(cell => !cell)) continue;
                        const key = namedRangeKey(name, local && worksheet.name);
                        namedRanges.set(key, { name, range, cells, sheet: worksheet.name, local });
                    }
                }
                hasPreviewTargets ||= Boolean(worksheet.charts?.length);
                const withAppearance = sheetFormats(worksheet.layout);
                const formatTable = worksheet.cellFormats === undefined ? [] : worksheet.cellFormats;
                if (!Array.isArray(formatTable)) throw new Error('The server returned invalid cell formatting.');
                const formats = formatTable.map(format => {
                    if (format == null) throw new Error('The server returned invalid cell formatting.');
                    return indexFormat(format);
                });
                const cells = new Map();
                const resultAddresses = [];
                let hasLimitedCalculations = false;
                for (const cell of worksheet.cells) {
                    const position = parseAddress(cell.address);
                    if (!position || address(position) !== cell.address || cells.has(cell.address)) {
                        throw new Error('The server returned an invalid cell address.');
                    }
                    let format = defaultFormat;
                    if (typeof cell.format === 'number') {
                        if (!isFormatId(cell.format) || cell.format >= formats.length) {
                            throw new Error('The server returned invalid cell formatting.');
                        }
                        format = formats[cell.format];
                    } else if (cell.format != null) {
                        format = indexFormat(cell.format);
                    }
                    cells.set(cell.address, { ...cell, format: withAppearance(format, cell.appearanceId) });
                    if (cell.fixedImportedResult === true) {
                        fixedImportedResultCount++;
                    } else if (hasFormulaOutput(cell)) {
                        resultAddresses.push(cell.address);
                        hasLimitedCalculations ||= !cell.calculated;
                    }
                }
                hasPreviewTargets ||= resultAddresses.length > 0;
                const merges = [];
                for (const { startRow, startColumn, endRow, endColumn } of worksheet.layout?.merges ?? []) {
                    if (![startRow, startColumn, endRow, endColumn].every(Number.isInteger) ||
                        startRow < 1 || startColumn < 1 || endRow < startRow || endColumn < startColumn ||
                        endRow > rowCount || endColumn > columnCount) continue;
                    const merge = { anchor: { row: startRow - 1, column: startColumn - 1 }, bottom: endRow - 1, right: endColumn - 1 };
                    merges.push(merge);
                }
                const styledTables = indexTableStyles(worksheet.layout);
                const editableHeaders = new Set();
                for (const table of worksheet.layout?.tables ?? []) {
                    if (!table.header || !validGridRange(table.range ?? {}) || !Array.isArray(table.editableHeaders)) continue;
                    const { startRow, startColumn, endColumn } = table.range;
                    for (let column = startColumn; column <= endColumn; column++) {
                        const key = address({ row: startRow - 1, column: column - 1 });
                        const cell = cells.get(key);
                        if (cell?.readOnly && cell.rawType === 'string' && !hasFormulaOutput(cell) &&
                            table.editableHeaders.includes(key)) editableHeaders.add(key);
                    }
                }
                const links = new Map();
                const blockedLinks = new Set();
                for (const [key, url] of Object.entries(worksheet.links ?? {})) {
                    const cell = cells.get(key);
                    if (cell && (cell.formula || cell.value) && safeWebAddress(url) && !mergeAt(parseAddress(key), { merges }))
                        links.set(key, url);
                    else blockedLinks.add(key);
                }
                const notes = new Map();
                for (const [key, text] of Object.entries(worksheet.notes ?? {})) {
                    if (typeof text === 'string' && !noteError(text) && visibleAddressPosition(worksheet, key))
                        notes.set(key, text);
                }
                return {
                    name: worksheet.name,
                    readOnly: worksheet.readOnly,
                    date1904: worksheet.date1904 === true,
                    readOnlyRows: indexRanges(worksheet.readOnlyRanges, 'read-only cell'),
                    tableInputRows: indexRanges(worksheet.layout?.tableInputs ?? [], 'table input'),
                    editableHeaders,
                    rowFormats: indexAxisFormats(worksheet.rowFormats, worksheet.layout?.rowAppearances, rowCount, withAppearance),
                    columnFormats: indexAxisFormats(worksheet.columnFormats, worksheet.layout?.columnAppearances, columnCount, withAppearance),
                    defaultFormat: withAppearance(indexFormat(worksheet.layout?.defaultFormat)),
                    layout: worksheet.layout,
                    autoFilter: worksheet.layout?.autoFilter && validGridRange(worksheet.layout.autoFilter)
                        ? gridBounds(worksheet.layout.autoFilter) : undefined,
                    styledTables,
                    validations: indexValidations(worksheet.layout),
                    conditionalFormats: indexConditionalFormats(worksheet.layout),
                    charts: worksheet.charts,
                    merges,
                    links,
                    blockedLinks,
                    notes,
                    canEditNotes: worksheet.canEditNotes === true,
                    internalLinks: new Map(),
                    resultAddresses,
                    hasLimitedCalculations,
                    cells
                };
            })
        };
        const sheets = new Map(indexed.sheets.map(worksheet => [worksheet.name, worksheet]));
        for (const worksheet of indexed.sheets) {
            const links = worksheet.layout?.internalLinks;
            if (!Array.isArray(links)) continue;
            for (const link of links) {
                const targetSheet = sheets.get(link?.targetSheet);
                if (!targetSheet) continue;
                const source = visibleAddressPosition(worksheet, link.address);
                const target = visibleAddressPosition(targetSheet, link.targetAddress);
                const sourceMerge = source && mergeAt(source, worksheet);
                if (source && target && (!sourceMerge || address(sourceMerge.anchor) === link.address) &&
                    !worksheet.internalLinks.has(link.address)) {
                    // Ambiguous projections may still navigate locally, but must never overwrite a web link.
                    if (worksheet.links.delete(link.address)) worksheet.blockedLinks.add(link.address);
                    worksheet.internalLinks.set(link.address, { targetSheet: targetSheet.name, target, editable: link.editable === true });
                }
            }
        }
        return { ...indexed, namedRanges, hasPreviewTargets, fixedImportedResultCount,
            hasLimitedCalculations: indexed.sheets.some(sheet => sheet.hasLimitedCalculations) };
    }

    function visibleAddressPosition(worksheet, cellAddress) {
        const position = typeof cellAddress === 'string' ? parseAddress(cellAddress) : null;
        if (!position || address(position) !== cellAddress) return null;
        const layout = worksheet.layout;
        if ((layout?.rowHeights?.[position.row + 1] ?? layout?.defaultRowHeight) === 0 ||
            (layout?.columnWidths?.[position.column + 1] ?? layout?.defaultColumnWidth) === 0) return null;
        return position;
    }

    function canReuseViewport(data, worksheet) {
        if (!worksheet || worksheet.name !== currentSheet?.name || !renderedWindow ||
            data.canEdit !== workbook.canEdit || data.canWrite !== workbook.canWrite ||
            data.sheets.length !== workbook.sheets.length ||
            data.sheets.some((sheet, index) => sheet.name !== workbook.sheets[index].name) ||
            dragging || fillDrag || worksheetContextAnchor || worksheetDialogOpen()) return false;
        const previous = currentSheet;
        const { appearances: oldStyles, ...oldLayout } = previous.layout ?? {};
        const { appearances: newStyles, ...newLayout } = worksheet.layout ?? {};
        if (previous.readOnly !== worksheet.readOnly || previous.date1904 !== worksheet.date1904 ||
            JSON.stringify(oldLayout) !== JSON.stringify(newLayout) ||
            JSON.stringify(previous.readOnlyRows) !== JSON.stringify(worksheet.readOnlyRows) ||
            JSON.stringify([...previous.links]) !== JSON.stringify([...worksheet.links]) ||
            JSON.stringify([...previous.notes]) !== JSON.stringify([...worksheet.notes]) ||
            JSON.stringify([...previous.internalLinks]) !== JSON.stringify([...worksheet.internalLinks])) return false;

        // A save can add or renumber styles even when only bold, fill, or a number format changed.
        // Compare the properties painted by applyBorders once per style. updateCellContent
        // refreshes numberCode and the editable formatting separately.
        const signatures = new Map();
        function signature(style) {
            if (!style) return '';
            if (!signatures.has(style)) {
                const { top, right, bottom, left, indent } = style;
                signatures.set(style, JSON.stringify([top, right, bottom, left, indent]));
            }
            return signatures.get(style);
        }
        if (signature(oldStyles?.[0]) !== signature(newStyles?.[0])) return false;
        const sameAppearance = (row, column, key = address({ row, column })) =>
            signature(oldStyles?.[appearanceIdAt(previous, key, row, column)]) ===
            signature(newStyles?.[appearanceIdAt(worksheet, key, row, column)]);
        for (const [row, { cells, merges }] of renderedRows) {
            for (const [column, cell] of cells) {
                const key = address({ row, column });
                if (!sameAppearance(row, column, key) ||
                    cell.hasAttribute('aria-readonly') !== Boolean(readOnlyCell(worksheet, key) && !canRenameHeader(worksheet, key))) return false;
            }
            for (const { anchor, right, bottom } of merges) {
                if (!sameAppearance(row, right) || !sameAppearance(bottom, anchor.column)) return false;
            }
        }
        return true;
    }

    function refreshSavedCells() {
        conditionalStats.clear();
        indexMatches();
        for (const [row, rendered] of renderedRows) {
            let changed = false;
            for (const [column, cell] of rendered.cells) {
                if (updateRenderedCell(cell, address({ row, column }), row, column)) changed = true;
            }
            if (changed) paintRowLabels(rendered);
        }
        renderCharts();
    }

    function showWorkbook(data, ownCellSave = false, view) {
        const name = view?.sheet ?? currentSheet?.name;
        const worksheet = data.sheets.find(worksheet => worksheet.name === name) ?? data.sheets[0];
        if (!ownCellSave || worksheet?.name !== currentSheet?.name) {
            filterView = undefined;
            if (filterDialog.open) filterDialog.close();
        }
        const reuse = ownCellSave && canReuseViewport(data, worksheet);
        if (reuse) {
            worksheet.merges = currentSheet.merges;
            worksheet.validations = currentSheet.validations;
        }
        peerRefreshPending = false;
        workbook = data;
        resetPendingCalculation();
        currentSheet = worksheet;
        if (view) {
            active = view.active ?? { row: 0, column: 0 };
            end = view.end ?? active;
            grid.scrollTo(view.left ?? 0, view.top ?? 0);
            selectedChart = undefined;
        }
        const heading = element('workbook-name');
        if (!reuse || heading.textContent !== data.name) {
            heading.textContent = data.name;
            heading.title = data.name;
            document.title = data.name + ' · CellBridge';
        }
        if (reuse) refreshSavedCells();
        else refreshSheet();
        refreshFilter();
    }

    function readWorkbook(signal) {
        return client.read(signal).then(indexWorkbook);
    }

    function busyForPeerRefresh() {
        const focused = document.activeElement;
        return Boolean(edit || applyingStructure || worksheetDialogOpen() || !sheetNameForm.hidden || submittedChanges || conflictRequiresReload || session.recoveryMessage ||
            dragging || fillDrag || axisResize || extending || focused === nameBox || findBar.contains(focused) ||
            element('format-tools').contains(focused) || Object.values(fontInputs).includes(focused) ||
            Object.values(alignments).includes(focused) || focused === numberFormat ||
            toolbar.querySelector('[aria-haspopup="menu"][aria-expanded="true"]') || colorTools.some(tool => tool.input === focused));
    }

    function installPeerWorkbook(data) {
        const focused = document.activeElement;
        const focusedTab = tabs.contains(focused) ? focused.textContent : null;
        if (currentSheet && !data.sheets.some(worksheet => worksheet.name === currentSheet.name)) {
            active = { row: 0, column: 0 };
            end = active;
            grid.scrollTo(0, 0);
        }
        undo.length = redo.length = 0;
        copiedRange = undefined;
        showWorkbook(data);
        updateControls();
        if (focusedTab && !focused.isConnected) {
            const replacement = [...tabs.children].find(button => button.textContent === focusedTab);
            (replacement ?? (currentSheet ? grid : null))?.focus({ preventScroll: true });
        }
    }

    async function load() {
        loadFailed = false;
        setNotice();
        updateControls();
        placeholder.textContent = 'Loading worksheet…';
        try {
            if (!documentId || !apiUrl) throw new Error('Open a workbook from the library.');
            client = new WorkbookClient(documentId, apiUrl);
            const data = await readWorkbook();
            const firstLoad = !workbook;
            showWorkbook(data);
            if (firstLoad && data.presenceScope) {
                session.collaborate({
                    snapshot: () => workbook,
                    busy: busyForPeerRefresh,
                    load: readWorkbook,
                    install: installPeerWorkbook,
                    onPeerChange: pending => {
                        if (peerRefreshPending === pending) return;
                        peerRefreshPending = pending;
                        if (pending && structureDialog.open && structureTarget?.chartTarget) {
                            structureStale = true;
                            showStructureMessage('The workbook changed. Close this dialog and select the chart again.');
                            configureStructure();
                        }
                        updateControls();
                    }
                });
            }
        } catch (error) {
            loadFailed = true;
            placeholder.textContent = 'Workbook unavailable';
            setNotice(error.message);
        }
        updateControls();
    }

    function mergeTargetMatches(original, fresh, cellAddress) {
        if (original.date1904 !== fresh.date1904 || readOnlyCell(original, cellAddress) || readOnlyCell(fresh, cellAddress)) return false;
        if (rangeIndexContains(original.tableInputRows, cellAddress) !== rangeIndexContains(fresh.tableInputRows, cellAddress)) return false;
        if (JSON.stringify(validationAt(original, cellAddress)) !== JSON.stringify(validationAt(fresh, cellAddress))) return false;
        const before = original.cells.get(cellAddress);
        const after = fresh.cells.get(cellAddress);
        if (Boolean(before) !== Boolean(after) || formatDifference(
            originalFormat(original, cellAddress, before), originalFormat(fresh, cellAddress, after))) return false;
        if (!before) return true;
        if (before.rawType !== after.rawType) return false;
        // A recalculated result can differ even when the cell's formula is unchanged.
        if (before.rawType === 'formula') return Boolean(before.formula) && before.formula === after.formula;
        return ['blank', 'string', 'number'].includes(before.rawType) &&
            before.formula === null && after.formula === null && before.value === after.value;
    }

    function sameMergeWorkbook(fresh) {
        return fresh?.canEdit && fresh.mergeScope === workbook.mergeScope && fresh.version.trim() &&
            fresh.version !== workbook.version && fresh.csrfToken.trim() &&
            fresh.sheets.length === workbook.sheets.length &&
            fresh.sheets.every((worksheet, index) => worksheet.name === workbook.sheets[index].name);
    }

    function sortNeighborMatches(original, fresh, cellAddress) {
        const after = fresh.cells.get(cellAddress);
        const before = original.cells.get(cellAddress);
        const formulaOutput = hasFormulaOutput(after);
        if (!formulaOutput && isBlankEntry(originalEntry(fresh, cellAddress))) return true;
        return formulaOutput === hasFormulaOutput(before) &&
            sameValue(originalEntry(original, cellAddress), originalEntry(fresh, cellAddress));
    }

    function sortRangeMatches(original, fresh, range) {
        const { top, bottom, left, right, checkLeft, checkRight } = range;
        if (containsValidation(range, fresh) || rangeHasMerges(fresh, range)) return false;
        for (let column = left; column <= right; column++) {
            if ((fresh.layout?.columnWidths?.[column + 1] ?? fresh.layout?.defaultColumnWidth) === 0) return false;
        }
        for (let row = top; row <= bottom; row++) {
            if ((fresh.layout?.rowHeights?.[row + 1] ?? fresh.layout?.defaultRowHeight) === 0) return false;
            if (checkLeft && !sortNeighborMatches(original, fresh, address({ row, column: left - 1 }))) return false;
            if (checkRight && !sortNeighborMatches(original, fresh, address({ row, column: right + 1 }))) return false;
            for (let column = left; column <= right; column++) {
                const cellAddress = address({ row, column });
                if (!mergeTargetMatches(original, fresh, cellAddress) ||
                    hasFormulaOutput(original.cells.get(cellAddress)) !== hasFormulaOutput(fresh.cells.get(cellAddress))) return false;
            }
        }
        return true;
    }

    function prepareMerge(fresh) {
        if (!sameMergeWorkbook(fresh)) return false;

        const originals = new Map(workbook.sheets.map(worksheet => [worksheet.name, worksheet]));
        const refreshed = new Map(fresh.sheets.map(worksheet => [worksheet.name, worksheet]));
        function sameDimension({ sheet, axis, index }) {
            const original = originals.get(sheet);
            const latest = refreshed.get(sheet);
            return original && latest && !latest.readOnly &&
                savedSizes(original, axis)?.[index] === savedSizes(latest, axis)?.[index];
        }
        for (const sizes of [submittedDimensions, dimensions]) {
            for (const change of sizes.values()) if (!sameDimension(change)) return false;
        }
        const targetMatches = (name, cellAddress) => mergeTargetMatches(originals.get(name), refreshed.get(name), cellAddress);
        const checkedSortRanges = new Map();
        let sortCellsRemaining = sortMergeScanLimit;
        function sortMatches(sortRange) {
            if (!sortRange) return true;
            const { sheet, top, bottom, left, right, checkLeft, checkRight } = sortRange;
            const key = JSON.stringify([sheet, top, bottom, left, right, checkLeft, checkRight]);
            if (!checkedSortRanges.has(key)) {
                // Check active sorts first. Treat unverified history as unsafe if we reach the scan limit.
                sortCellsRemaining -= (bottom - top + 1) * (right - left + 1 + Number(checkLeft) + Number(checkRight));
                checkedSortRanges.set(key, sortCellsRemaining >= 0 &&
                    sortRangeMatches(originals.get(sheet), refreshed.get(sheet), sortRange));
            }
            return checkedSortRanges.get(key);
        }
        // Edits made during the request will be carried forward to the fresh view, including an open draft.
        for (const changedSheets of [submittedChanges, pending]) {
            for (const [name, cells] of changedSheets) {
                if ([...cells.keys()].some(cellAddress => !targetMatches(name, cellAddress))) return false;
            }
        }
        for (const sorts of [submittedSorts, pendingSorts]) {
            for (const sortRange of sorts) {
                if (!sortMatches(sortRange)) return false;
            }
        }
        if (edit && !targetMatches(edit.sheet, edit.address)) return false;
        if (!fitsSaveRequest(pending, fresh)) return false;

        // Keep only transactions that can still be applied in order without restoring an older server value.
        for (const history of [undo, redo]) {
            const lastUnsafe = history.findLastIndex(transaction =>
                transaction.restore || !sortMatches(transaction.sortRange) ||
                transaction.resized?.some(change => !sameDimension({ ...change, sheet: transaction.sheet })) ||
                transaction.changes.some(change => !targetMatches(transaction.sheet, change.address)));
            if (lastUnsafe >= 0) history.splice(0, lastUnsafe + 1);
        }
        return true;
    }

    function postChanges(attempt, base, changes) {
        if (!fitsSaveRequest(changes, base, undefined, submittedDimensions)) throw new Error(requestLimitMessage);
        return attempt.post(async () => indexWorkbook(await client.save(base.version, cellChanges(changes, base), base.csrfToken,
            base.history ?? undefined, submittedDimensions.size ? [...submittedDimensions.values()] : undefined)));
    }

    // Like a cell, a size can be changed again or undone while the previous
    // value is in flight. If undone, put the pre-save native size back next.
    function dimensionsAfterSave(latest) {
        if (!submittedDimensions.size) return latest;
        const remaining = new Map(latest);
        for (const [key, submitted] of submittedDimensions) {
            if (latest.get(key)?.size === submitted.size) remaining.delete(key);
            else if (!latest.has(key)) {
                const worksheet = workbook.sheets.find(sheet => sheet.name === submitted.sheet);
                const size = savedSizes(worksheet, submitted.axis)?.[submitted.index] ?? null;
                remaining.set(key, { ...submitted, size });
            }
        }
        return remaining;
    }

    function snapshotPendingChanges() {
        submittedChanges = pending;
        submittedDimensions = dimensions;
        submittedSorts = new Set(pendingSorts);
        submittedValidationChanges = new Map();
        for (const [name, cells] of submittedChanges) {
            const worksheet = workbook.sheets.find(sheet => sheet.name === name);
            for (const [address, entry] of cells) {
                const validation = validationAt(worksheet, address);
                if (!validation) continue;
                const original = originalEntry(worksheet, address);
                if (sameValue(original, entry) || validationAcceptsEntry(validation, original)) continue;
                if (!submittedValidationChanges.has(name)) submittedValidationChanges.set(name, new Map());
                submittedValidationChanges.get(name).set(address, original);
            }
        }
    }

    async function saveWithReconciliation(attempt) {
        try {
            return await postChanges(attempt, workbook, submittedChanges);
        } catch (error) {
            if (error.status !== 409) throw error;
            if (resetPendingCalculation({ discardDisplayResults: true })) renderPendingResults();
            submittedValidationChanges = undefined;
            updateControls();
            updateNotice();
            if (structureDialog.open || applyingStructure) structureStale = true;
            attempt.checkSavePermission();
            if (typeof workbook.mergeScope !== 'string' || !workbook.mergeScope.trim()) throw error;

            const fresh = await readWorkbook().catch(() => null);
            attempt.checkSavePermission();
            if (!prepareMerge(fresh)) {
                if (sameMergeWorkbook(fresh)) recoverySheets = fresh.sheets;
                conflictRequiresReload = true;
                throw error;
            }
            // Edits made during the retry must start from the server values we just checked.
            showWorkbook(fresh);
            // The first batch was rejected. Take a new snapshot so the retry includes newer edits and undos.
            snapshotPendingChanges();
            updateControls();
            updateNotice();
        }

        if (!submittedChanges.size && !submittedDimensions.size) return workbook;
        try {
            return await postChanges(attempt, workbook, submittedChanges);
        } catch (error) {
            if (error.status === 409) conflictRequiresReload = true;
            throw error;
        }
    }

    async function save(automatic, attempt) {
        if (submittedChanges || postingStructure || conflictRequiresReload || !workbook?.canEdit ||
            (automatic && (edit || saveError || structureDialog.open || sortDialog.open))) return false;
        if (edit?.header && editChanged()) return !edit.composing && renameHeader(edit, attempt);
        if (!finishEdit()) return false;
        return saveCells(automatic, attempt);
    }

    async function saveCells(automatic, attempt) {
        if (pendingCalculation?.rejected) {
            setNotice();
            return false;
        }
        if (!pending.size && !dimensions.size) return;
        snapshotPendingChanges();
        recoverySheets = undefined;
        // Keep a finished preview visible until the save returns. Replacing the
        // workbook or making another edit invalidates it.
        if (pendingCalculation && !pendingCalculation.sheets) resetPendingCalculation();
        updateCalculationStatus();
        saveError = '';
        setNotice();
        updateControls();
        let saveFailure;
        try {
            const original = workbook;
            const data = await saveWithReconciliation(attempt);
            const reconciled = workbook !== original;
            if (data.historyReset || (workbook.history && !data.history)) trimStructureHistory();
            pending = changesAfterSave(pending, data);
            dimensions = dimensionsAfterSave(dimensions);
            // Rebase the sort history changes made while this snapshot was saving.
            for (const sortRange of submittedSorts) togglePendingSort(sortRange);
            acknowledgeFormats(data);
            if (submittedValidationChanges?.size) {
                const lastRestricted = undo.findLastIndex(submittedUndoCell);
                if (lastRestricted >= 0) {
                    // Older transactions cannot be reached without reversing this one first.
                    undo.splice(0, lastRestricted + 1);
                    notice = 'Undo history was shortened because a saved edit replaced a value that fails cell validation.';
                }
            }
            lastSaveAutomatic = automatic;
            if (data !== workbook) showWorkbook(data, !reconciled && !submittedSorts.size);
            session.setRecoveryNeeded(Boolean(recoveryCommand), structureDialog.open ? structureDialog : undefined);
            // End the flush if the user started another draft while this revision was saving.
            if (editChanged()) return false;
        } catch (error) {
            saveFailure = error;
            // An explicit save can beat the preview. Only flag the formula the
            // server actually saw, not a correction made while it was saving.
            if (error.status === 422 && error.address && submittedChanges.get(error.sheet)?.get(error.address)?.formula)
                return false;
            if (session.recoveryMessage) uncertainCells = submittedChanges;
            if (!session.isSaveUnavailable(error)) session.setRecoveryNeeded(true);
            if (!session.isSaveUnavailable(error) && !session.recoveryMessage) {
                saveError = error.message + (error.status === 409 ? ' Copy your changes before reloading.' : ' Your changes are still here.');
            }
            return false;
        } finally {
            const rejected = saveFailure?.status === 422 && submittedChanges.get(saveFailure.sheet)?.get(saveFailure.address);
            submittedChanges = undefined;
            submittedDimensions = undefined;
            submittedSorts = undefined;
            // An unconfirmed write can still have replaced the invalid original.
            if (!session.recoveryMessage) submittedValidationChanges = undefined;
            if (!pending.size) pendingSorts.clear();
            const previousCalculation = pendingCalculation;
            if (previousCalculation && (!previousCalculation.sheets || conflictRequiresReload) &&
                resetPendingCalculation({ discardDisplayResults: Boolean(saveFailure && !rejected?.formula), skipPreview: saveFailure?.status === 409 })) {
                renderPendingResults();
            }
            if (pendingCalculation && rejected?.formula &&
                pending.get(saveFailure.sheet)?.get(saveFailure.address)?.value === rejected.value)
                pendingCalculation.rejected = { sheet: saveFailure.sheet, address: saveFailure.address, value: rejected.value };
            updateValueBar();
            updateControls();
            updateNotice();
        }
    }

    function canEditSelection() {
        return hasVisibleSelection() && !readOnlySheet(currentSheet) &&
            (!edit || edit.sheet === currentSheet.name);
    }

    function canAuthorStructure() {
        return workbook?.canWrite === true && !readOnlySheet(currentSheet) &&
            (!edit || edit.sheet === currentSheet.name) &&
            !conflictRequiresReload && !session.recoveryMessage;
    }

    function selectedCellAddress() {
        if (!hasVisibleSelection() || selectedChart || end.rangeOrigin || !positionVisible(active) ||
            active.row !== end.row || active.column !== end.column || peerRefreshPending ||
            conflictRequiresReload || session.recoveryMessage || (edit && edit.sheet !== currentSheet.name)) return;
        return address(active);
    }

    function selectedNote() {
        const range = selectedCellAddress();
        if (!range) return;
        const text = currentSheet.notes.get(range);
        const editable = currentSheet.canEditNotes && canAuthorStructure();
        if (!editable && !text) return;
        const { value, formula } = edit ?? entryAt(currentSheet, range);
        return { range, text, editable, value, formula, label: !text ? 'Add note' : editable ? 'Edit note' : 'View note' };
    }

    function selectedHyperlink() {
        const range = selectedCellAddress();
        if (!range || currentSheet.blockedLinks.has(range)) return;
        const url = currentSheet.links.get(range);
        const internal = currentSheet.internalLinks.get(range);
        const entry = edit ?? entryAt(currentSheet, range);
        const canAdd = !url && !internal && !readOnlyCell(currentSheet, range) && entry.value !== '';
        const allowWeb = Boolean(url || canAdd && !mergeAt(active));
        const allowInternal = Boolean(internal || canAdd && !entry.formula);
        // Only a supported server-projected link may bypass its own cell lock.
        const editable = canAuthorStructure() && !currentSheet.cells.get(range)?.fixedImportedResult &&
            (internal ? internal.editable : allowWeb || allowInternal);
        if (!editable && !url && !internal) return;
        return { range, url, internal, allowWeb, allowInternal, editable, value: entry.value, formula: entry.formula,
            label: !url && !internal ? 'Add link' : editable ? 'Edit link' : 'View link' };
    }

    function panelSelection() {
        return { worksheet: currentSheet, selection: rangeLabel(bounds()), pending, chart: selectedChart };
    }

    function panelReview(target) {
        if (target.worksheet !== currentSheet || target.pending !== pending || peerRefreshPending)
            return 'The worksheet changed. Close this panel and review the selection.';
        if (edit) return 'Finish editing the cell first.';
        if (selectedChart !== target.chart || target.selection !== rangeLabel(bounds()))
            return 'Return to ' + (target.chartTarget?.title ?? target.selection) + ' to apply this change.';
        if (target.keyColumn !== undefined && target.keyColumn !== active.column)
            return 'Select the range starting in column ' + columnName(target.keyColumn) + ' to sort by that column.';
        return '';
    }

    function refreshPanelTarget() {
        if (applyingStructure) return;
        if (sortDialog.open) configureSort();
        if (structureDialog.open) {
            const review = panelReview(structureTarget);
            const warning = element('structure-review');
            if (warning.textContent !== review) {
                warning.textContent = review;
                warning.hidden = !review;
                configureStructure();
            }
        }
    }

    function worksheetDialogOpen() {
        return structureDialog.open || sortDialog.open || filterDialog.open;
    }

    function canOpenWorksheetAction() {
        return canAuthorStructure() && worksheetActionAvailable();
    }

    function worksheetActionAvailable() {
        return !applyingStructure && !submittedChanges && !worksheetDialogOpen();
    }

    function canOpenContextMenu(anchor) {
        if (!window.CellBridgeMenu || chartDrag) return false;
        const viewable = anchor === grid
            ? currentSheet?.links.has(address(active)) || currentSheet?.internalLinks.has(address(active)) || currentSheet?.notes.has(address(active))
            : anchor?.matches('.external-link, .internal-link, .has-note');
        if (viewable && canInteractWithWorksheet()) return true;
        return canOpenInteractiveWorksheetAction();
    }

    function isContextMenuKey(event) {
        return !event.isComposing && !event.altKey && !event.ctrlKey && !event.metaKey &&
            (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10'));
    }

    function updateContextHeaderStops() {
        const buttons = window.CellBridgeMenu && canAuthorStructure() && hasVisibleSelection()
            ? [columnHeaders[active.column], renderedRows.get(active.row)?.header]
                .map(header => header?.querySelector('button')).filter(Boolean)
            : [];
        for (const button of contextHeaderButtons) {
            if (!buttons.includes(button)) button.tabIndex = -1;
        }
        for (const button of buttons) {
            if (button.tabIndex !== 0) button.tabIndex = 0;
        }
        contextHeaderButtons = buttons;
    }

    function closeWorksheetContextMenu() {
        if (worksheetContextAnchor) window.CellBridgeMenu.close(true);
    }

    function openWorksheetContextMenu(anchor, label, items, event) {
        const worksheet = currentSheet;
        const menu = window.CellBridgeMenu;
        const header = anchor.classList.contains('axis-actions');
        menu.open({
            anchor, label, event,
            items: items.map(item => item && {
                ...item,
                run() {
                    if (anchor.isConnected && currentSheet === worksheet && canOpenContextMenu(anchor)) item.run(anchor);
                }
            }),
            onClose() {
                worksheetContextAnchor = undefined;
                if (header) anchor.setAttribute('aria-expanded', 'false');
                // The grid owns navigation through aria-activedescendant.
                if (anchor.classList.contains('cell') && document.activeElement === anchor) grid.focus({ preventScroll: true });
            }
        });
        worksheetContextAnchor = menu.isOpen ? anchor : undefined;
        if (header && worksheetContextAnchor) anchor.setAttribute('aria-expanded', 'true');
    }

    const structureCommandLabels = {
        defineName: 'Define name',
        editName: 'Edit name',
        removeName: 'Remove name',
        setDropdown: 'Create dropdown',
        removeDropdown: 'Remove dropdown',
        setValidation: 'Data validation',
        removeValidation: 'Remove validation',
        setNote: 'Set note',
        removeNote: 'Remove note',
        setHyperlink: 'Set link',
        removeHyperlink: 'Remove link',
        setInternalLink: 'Set worksheet link',
        removeInternalLink: 'Remove worksheet link',
        freezePanes: 'Freeze panes',
        setAutoFilter: 'Set worksheet filter range',
        removeAutoFilter: 'Remove filter arrows',
        hideGridlines: 'Hide gridlines',
        showGridlines: 'Show gridlines',
        addSheet: 'Add worksheet',
        moveSheet: 'Move worksheet',
        duplicateSheet: 'Duplicate worksheet',
        renameSheet: 'Rename worksheet',
        deleteSheet: 'Delete worksheet',
        insertRow: 'Insert row',
        deleteRow: 'Delete row',
        insertColumn: 'Insert column',
        deleteColumn: 'Delete column',
        rowHeight: 'Set row height',
        columnWidth: 'Set column width',
        merge: 'Merge cells',
        split: 'Unmerge cells',
        border: 'Apply borders',
        createTable: 'Create table',
        renameTable: 'Rename table',
        resizeTable: 'Resize table',
        styleTable: 'Change table style',
        renameTableHeader: 'Rename table header',
        toggleTableTotals: 'Toggle table totals row',
        setTableColumnFormula: 'Set calculated column formula',
        clearTableColumnFormula: 'Replace calculated column with values',
        deleteTable: 'Convert table to range',
        addChart: 'Insert chart',
        updateChart: 'Edit chart',
        deleteChart: 'Delete chart',
        positionChart: 'Position chart',
        addRule: 'Add conditional formatting',
        editRule: 'Manage conditional formatting rules',
        removeRule: 'Remove conditional formatting rule',
        clearRules: 'Clear conditional formatting'
    };

    function structureMenuItem(kind, target, run = anchor => startStructure(kind, target, anchor)) {
        return {
            label: kind === 'toggleTableBandedRows' ? bandingLabel(!tableAt(target.first).showRowStripes) : structureCommandLabels[kind],
            shortcut: kind === 'updateChart' ? 'F2' : undefined,
            destructive: kind === 'deleteRow' || kind === 'deleteColumn' || kind === 'deleteChart',
            run
        };
    }

    function tableAt({ row, column }) {
        return currentSheet.layout?.tables?.find(({ range }) => validGridRange(range) &&
            range.startRow <= row + 1 && range.endRow >= row + 1 &&
            range.startColumn <= column + 1 && range.endColumn >= column + 1);
    }

    function selectionTarget({ top, bottom, left, right } = bounds()) {
        return { first: { row: top, column: left }, last: { row: bottom, column: right } };
    }

    function visibleRangeRect(first, last) {
        const start = renderedCell(first)?.getBoundingClientRect();
        const end = renderedCell(last)?.getBoundingClientRect();
        if (!start || !end) return renderedCell(active)?.getBoundingClientRect();
        return { left: start.left, top: start.top, right: end.right, bottom: end.bottom };
    }

    function canManageNames() {
        return canAuthorStructure() && !selectedChart && !filterView && !peerRefreshPending;
    }

    function canNameSelection() {
        return canManageNames() && hasVisibleSelection();
    }

    const validationCellLimit = 10000;

    function validationTarget(dropdownOnly = false) {
        const layout = currentSheet?.layout;
        if ((dropdownOnly ? layout?.canEditDropdowns : layout?.canEditValidations) !== true ||
            !canAuthorStructure() || !hasVisibleSelection() ||
            selectedChart || filterView || peerRefreshPending) return;
        const range = bounds();
        const { top, bottom, left, right } = range;
        const rule = validationAt(currentSheet, address({ row: top, column: left }));
        if (rule) {
            if (rule.ranges.length !== 1 || (dropdownOnly ? !rule.literalList : !rule.editable)) return;
            const [whole] = indexRanges(rule.ranges, 'validation');
            // A merged cell can display a wider rectangle than its validation target.
            const merge = mergeAt({ row: top, column: left });
            const oneCell = top === bottom && left === right || merge && merge.anchor.row === top &&
                merge.anchor.column === left && merge.bottom === bottom && merge.right === right;
            if (!oneCell && rangeLabel(range) !== rangeLabel(whole)) return;
            return { ...selectionTarget(whole), rule };
        }
        if (containsValidation(range) || (bottom - top + 1) * (right - left + 1) > validationCellLimit ||
            dropdownOnly && (rangeHasMerges(currentSheet, range) || overlapsTable(selectionTarget(range)))) return;
        if (currentSheet.readOnlyRows.some(other => other.top <= bottom && other.bottom >= top &&
            other.left <= right && other.right >= left)) return;
        for (const { key } of populatedPositions(range)) if (readOnlyCell(currentSheet, key)) return;
        return selectionTarget(range);
    }

    function isTableHeader(table, first, last) {
        return table?.header && first.row === table.range.startRow - 1 &&
            first.row === last.row && first.column === last.column;
    }

    function overlapsTable({ first, last }) {
        return currentSheet.layout?.tables?.some(({ range }) => validGridRange(range) &&
            range.startRow <= last.row + 1 && range.endRow >= first.row + 1 &&
            range.startColumn <= last.column + 1 && range.endColumn >= first.column + 1);
    }

    function updateLinkShortcut() {
        const { label, aria } = linkShortcut();
        element('hyperlink-shortcut').textContent = label;
        hyperlinkButton.setAttribute('aria-keyshortcuts', aria);
        hyperlinkButton.title = hyperlinkButton.getAttribute('aria-label') + ' (' + label + ')';
        const linkedRows = new Set();
        for (const cell of rows.querySelectorAll('.external-link, .internal-link')) {
            const internal = currentSheet.internalLinks.get(address(positionFromCell(cell)));
            const keys = internal ? internalLinkKeys(internal) : aria;
            cell.setAttribute('aria-keyshortcuts', keys + (cell.classList.contains('has-note') ? ' Shift+F2' : ''));
            linkedRows.add(Number(cell.dataset.row));
        }
        for (const row of linkedRows) paintRowLabels(renderedRows.get(row));
        if (!edit && (currentSheet?.links.has(address(active)) || currentSheet?.internalLinks.has(address(active)))) updateValueBar();
    }
    document.addEventListener('editorcommandschemechange', updateLinkShortcut);
    updateLinkShortcut();

    function updateDirectLink(link) {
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

    function updateWorksheetActions() {
        const visible = hasVisibleSelection();
        const note = selectedNote();
        const noteLabel = note?.label ?? 'Add note';
        noteButton.disabled = !note || applyingStructure || Boolean(submittedChanges);
        if (noteButton.getAttribute('aria-label') !== noteLabel) {
            noteButton.setAttribute('aria-label', noteLabel);
            noteButton.title = noteLabel + ' (Shift+F2)';
        }
        const link = selectedHyperlink();
        const label = link?.label ?? 'Add link';
        hyperlinkButton.disabled = !link || applyingStructure || Boolean(submittedChanges);
        const linked = Boolean(link?.url || link?.internal);
        hyperlinkButton.classList.toggle('has-link', linked);
        updateDirectLink(structureDialog.open || hyperlinkButton.disabled ? undefined : link);
        if (hyperlinkButton.getAttribute('aria-label') !== label) {
            hyperlinkLabel.hidden = !linked;
            hyperlinkLabel.textContent = linked ? link.editable ? 'Edit' : 'View' : '';
            hyperlinkButton.setAttribute('aria-label', label);
            hyperlinkButton.title = label + ' (' + linkShortcut().label + ')';
        }
        const blocked = !canAuthorStructure() || applyingStructure || Boolean(submittedChanges);
        const chart = chartLayer.querySelector('.chart-selected');
        const chartTarget = chartTargets.get(chart);
        const target = selectionTarget();
        const { first, last } = target;
        const allowStructure = visible && !containsValidation(bounds());
        const allowShift = !workbook?.sheets.some(hasValidationReferences);
        const table = !blocked && visible && !chart && tableAt(first);
        const tableCommands = table ? tableActions(table, target) : [];
        const chartAvailable = !blocked && chartTarget && chartTargetMatches(chartTarget);
        const merged = visible && rangeHasMerges(currentSheet, bounds());
        const touchesTable = visible && overlapsTable(target);
        const dataRows = last.row - first.row;
        const valueColumns = last.column - first.column;
        const available = {
            setDropdown: !blocked && Boolean(validationTarget(true)),
            setValidation: !blocked && Boolean(validationTarget()),
            editRule: Boolean(currentSheet?.conditionalFormats?.editable.length) && !chart && !filterView && !peerRefreshPending,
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
            createTable: allowStructure && !merged && !touchesTable,
            addChart: dataRows >= 1 && dataRows <= 128 && valueColumns >= 1 && valueColumns <= 6
        };
        structureButton.disabled = blocked;
        const layout = currentSheet?.layout;
        namesButton.disabled = viewNamesButton.disabled = applyingStructure || Boolean(submittedChanges) ||
            !currentSheet || (!canNameSelection() && !workbook.namedRanges.size);
        viewToolsButton.disabled = blocked && viewNamesButton.disabled;
        freezeFirstRow.disabled = freezeFirstColumn.disabled = toggleGridlines.disabled = blocked;
        extendViewButton.disabled = blocked || !visible;
        freezePanes.disabled = blocked || !visible || (active.row === 0 && active.column === 0);
        unfreezePanes.disabled = blocked || !(layout?.frozenRows || layout?.frozenColumns);
        const gridlineLabel = layout?.showGridLines === false ? 'Show gridlines' : 'Hide gridlines';
        if (toggleGridlines.textContent !== gridlineLabel) toggleGridlines.textContent = gridlineLabel;
        const savedFilter = currentSheet?.autoFilter && rangeLabel(currentSheet.autoFilter);
        const filterBlocked = blocked || layout?.canEditAutoFilter !== true || Boolean(filterView) || peerRefreshPending;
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
        tableToolsButton.disabled = !tableCommands.length;
        chartToolsButton.disabled = !chartAvailable;
        grid.toggleAttribute('data-can-author', !blocked);
        for (const button of structureShortcuts) {
            const kind = button.dataset.structureCommand;
            if (tableTools.contains(button)) {
                button.disabled = !tableCommands.includes(kind);
                if (kind === 'toggleTableBandedRows') {
                    const label = bandingLabel(!table?.showRowStripes);
                    if (button.textContent !== label) button.textContent = label;
                }
            } else if (chartTools.contains(button)) {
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

    const rowActions = ['insertRow', 'deleteRow', 'rowHeight'];
    const columnActions = ['insertColumn', 'deleteColumn', 'columnWidth'];

    function canHideRange(offsets, start, end) {
        return offsets[start] > offsets[0] || offsets[end + 1] < offsets.at(-1);
    }

    function setAxisVisibility(axis, type, start, end) {
        if (!canOpenWorksheetAction() || !finishEdit()) return;
        const row = axis === 'row';
        const offsets = row ? rowOffsets : columnOffsets;
        if (type === 'hide' && !canHideRange(offsets, start, end)) return;
        const range = rangeAddress({ ...active, [axis]: start }, { ...active, [axis]: end });
        void runStructure({ kind: row ? 'rowHeight' : 'columnWidth', sheet: currentSheet.name, range, type });
    }

    function bandingLabel(show) {
        return show ? 'Show banded rows' : 'Hide banded rows';
    }

    function tableActions(table, { first, last }) {
        const commands = ['styleTable'];
        const withinTable = last.row < table.range.endRow && last.column < table.range.endColumn;
        if (withinTable) commands.push('toggleTableBandedRows');
        if (containsValidation(gridBounds(table.range))) return commands;
        commands.push('resizeTable', 'deleteTable');
        if (withinTable) commands.push('renameTable');
        if (table.header && first.row === last.row && first.column === last.column) {
            if (isTableHeader(table, first, last)) {
                if (canEditHeader(address(first))) commands.unshift('renameTableHeader');
            } else {
                commands.push('setTableColumnFormula');
                if (table.calculatedColumns?.includes(first.column + 1)) commands.push('clearTableColumnFormula');
            }
            commands.push('toggleTableTotals');
        }
        return commands;
    }

    function openAxisContextMenu(axis, index, anchor, event) {
        if (event.type === 'click' && edit && (!canOpenWorksheetAction() || !finishEdit())) return;
        if (!canOpenContextMenu(anchor)) return;
        const position = nearestVisiblePosition({ ...active, [axis]: index });
        if (!position || position[axis] !== index) return;
        const target = { first: position, last: position };
        const commands = axis === 'row' ? rowActions : columnActions;
        const allowShift = !workbook.sheets.some(hasValidationReferences);
        const items = commands.filter(kind => allowShift || kind === 'rowHeight' || kind === 'columnWidth')
            .map(kind => structureMenuItem(kind, target));
        items.push(autoFitAction(axis, index));
        const offsets = axis === 'row' ? rowOffsets : columnOffsets;
        items.push(null, { label: 'Hide ' + axis, disabled: !canHideRange(offsets, index, index),
            run: () => setAxisVisibility(axis, 'hide', index, index) });
        items.push(...adjacentUnhideActions(axis, index));
        openWorksheetContextMenu(anchor, anchor.title, items, event);
    }

    function autoFitAction(axis, index) {
        return { id: 'autoFit-' + axis, label: axis === 'row' ? 'AutoFit row height' : 'AutoFit column width', aliases: 'auto fit resize',
            run: () => autoFitAxis(axis, index) };
    }

    function adjacentUnhideActions(axis, index) {
        const offsets = axis === 'row' ? rowOffsets : columnOffsets;
        const items = [];
        for (const step of [-1, 1]) {
            const neighbor = axisStep(offsets, index, step) ?? (step < 0 ? -1 : offsets.length - 1);
            const start = Math.min(index, neighbor) + 1, end = Math.max(index, neighbor) - 1;
            if (start > end) continue;
            const label = i => axis === 'row' ? String(i + 1) : columnName(i);
            const target = start === end ? axis + ' ' + label(start) : axis + 's ' + label(start) + '–' + label(end);
            items.push({ id: 'unhide-' + axis + '-' + step, label: 'Unhide ' + target,
                run: () => setAxisVisibility(axis, 'unhide', start, end) });
        }
        return items;
    }

    function openCellContextMenu(anchor, event) {
        if (!canOpenContextMenu(anchor) || !hasVisibleSelection()) return;
        if (selectedChart) selectChart();
        const target = selectionTarget();
        const { first, last } = target;
        const range = rangeAddress(first, last);
        const label = 'Worksheet actions for ' + range;
        const copy = { label: 'Copy', shortcut: mac ? 'Meta+C' : 'Control+C', run: copySelection };
        const link = selectedHyperlink();
        const cellActions = link ? [{
            label: link.label, shortcut: linkShortcut().shortcut,
            run: anchor => openStructure('setHyperlink', target, { anchor })
        }] : [];
        const note = selectedNote();
        if (note) cellActions.push({
            label: note.label, shortcut: 'Shift+F2', run: anchor => openStructure('setNote', target, { anchor })
        });
        if (validationTarget()) cellActions.push(structureMenuItem('setValidation', target));
        if (canAuthorStructure() && !filterView && !peerRefreshPending &&
            currentSheet.conditionalFormats?.editable.some(rule => conditionalRangeContains(rule, active.row, active.column)))
            cellActions.push(structureMenuItem('editRule', target));
        if (!inputNavigation.hidden && !nextInput.disabled)
            cellActions.push({ label: 'Next input', run: () => nextInput.click() },
                { label: 'Previous input', run: () => previousInput.click() });
        if (!canAuthorStructure()) {
            if (cellActions.length) openWorksheetContextMenu(anchor, label, [copy, ...cellActions], event);
            return;
        }
        const multipleCells = first.row !== last.row || first.column !== last.column;
        const table = tableAt(first);
        const touchesTable = table || overlapsTable(target);
        const merged = rangeHasMerges(currentSheet, bounds());
        const formatting = [];
        if (merged) formatting.push(structureMenuItem('split', target));
        else {
            if (!touchesTable && multipleCells) formatting.push(structureMenuItem('merge', target));
            if (!unsupportedSelectionEdges.size) formatting.push(structureMenuItem('border', target));
        }
        if (table) {
            const actions = tableActions(table, target);
            if (actions.includes('resizeTable'))
                formatting.push(structureMenuItem(actions.includes('renameTableHeader') ? 'renameTableHeader' : 'resizeTable', target));
            if (!multipleCells) {
                for (const kind of ['renameTable', 'toggleTableBandedRows', 'clearTableColumnFormula'])
                    if (actions.includes(kind)) formatting.push(structureMenuItem(kind, target));
            }
        } else if (!touchesTable && !merged) {
            formatting.push(structureMenuItem('createTable', target));
        }
        openWorksheetContextMenu(anchor, label, [
            copy,
            ...Object.entries(pasteButtons).map(([mode, button]) => ({
                label: button.textContent, disabled: button.disabled, title: button.title, run: () => pasteCopiedCells(mode)
            })),
            { label: 'Paste text', title: 'Paste plain text from the clipboard', run: pasteSelectionText },
            clearContentsAction(target),
            ...cellActions,
            ...(formatting.length && !containsValidation(bounds()) ? [null, ...formatting] : [])
        ], event);
    }

    function clearContentsAction({ first, last }) {
        const requiresValue = first.row === last.row && first.column === last.column &&
            validationAt(currentSheet, address(first))?.allowBlank === false;
        return { id: 'clearContents', label: 'Clear contents', shortcut: 'Delete',
            title: requiresValue ? 'This input requires a value.' : undefined,
            disabled: requiresValue || clearChanges({ skipped: 0 }).next().done, run: clearSelectionContents };
    }

    function worksheetCommandReason(node) {
        if (!node.disabled) return;
        if (!currentSheet) return 'No worksheet is open.';
        if (applyingStructure || submittedChanges) return 'Wait for the save to finish.';
        if (node === unfreezePanes && !currentSheet.layout?.frozenRows && !currentSheet.layout?.frozenColumns)
            return 'No panes are frozen.';
        if (node === fillDown && canEditSelection()) return 'Select at least two rows.';
        if (node === fillRight && canEditSelection()) return 'Select at least two columns.';
        const kind = node.dataset.structureCommand;
        if (kind === 'showRows' && !hasHiddenRows) return 'No rows are hidden.';
        if (kind === 'showColumns' && !hasHiddenColumns) return 'No columns are hidden.';
        if (kind === 'editRule' && !currentSheet.conditionalFormats?.editable.length)
            return 'This sheet has no conditional formatting rules you can edit here.';
        if (kind === 'editRule' && filterView) return 'Clear the filter view first.';
        if ((node === addSheetButton || node === sheetMenuButton) && !sheetNameForm.hidden)
            return 'Finish naming the worksheet first.';
        if (kind || node === hyperlinkButton || node === noteButton || node.closest('#view-tools, .sheet-actions')) {
            if (readOnlySheet(currentSheet) || !workbook.canWrite) return 'This worksheet is read-only.';
            if (conflictRequiresReload || session.recoveryMessage) return 'Reopen the workbook to continue editing.';
            if (edit && edit.sheet !== currentSheet.name) return 'Finish editing the formula first.';
            if (!hasVisibleSelection()) return 'Select visible cells.';
        }
        if (node === setAutoFilter || node === removeAutoFilter) {
            if (filterView) return 'Clear the filter view first.';
            if (!currentSheet.layout?.canEditAutoFilter) return 'Open this worksheet in Excel to change its filter arrows.';
            if (node === setAutoFilter) return tableRangeConflict(bounds(), true) || 'Select a new range with headers and data rows.';
        }
        if (['insertRow', 'deleteRow', 'insertColumn', 'deleteColumn'].includes(kind) && workbook.sheets.some(hasValidationReferences))
            return 'A validation list references worksheet cells. Insert or delete rows and columns in Excel.';
        if (kind === 'setValidation') {
            if (!currentSheet.layout?.canEditValidations) return 'Open this worksheet in Excel to change data validation.';
            if (filterView) return 'Clear the filter view first.';
            if (containsValidation(bounds())) return 'Select one cell in an editable rule or its entire range.';
            return 'Choose up to 10,000 editable cells.';
        }
        if (kind === 'border' && unsupportedSelectionEdges.size) return 'This selection contains a read-only border edge.';
        if (currentSheet.validations.length) {
            if (['merge', 'split', 'border', 'createTable'].includes(kind) && containsValidation(bounds()))
                return 'Select cells outside the validated inputs.';
            if (tableTools.contains(node) && kind !== 'styleTable' && kind !== 'toggleTableBandedRows') {
                const table = tableAt(selectionTarget().first);
                if (table && containsValidation(gridBounds(table.range)))
                    return 'This table contains validated inputs. You can still change its style.';
            }
            if (kind === 'setDropdown' && !currentSheet.layout.canEditDropdowns)
                return 'Open this worksheet in Excel to change data validation.';
            if (kind === 'setDropdown' && containsValidation(bounds()))
                return 'Select one dropdown or a range without validation rules.';
            if ((node === sortAscending || node === sortDescending) && containsValidation(bounds()))
                return 'Select a sort range without validated inputs.';
            if ((node === autoSumButton || node === pasteButtons.formatting || node.closest('#formatting, #format-tools') ||
                [numberFormat, currencyButton, groupDigits, increaseDecimal, decreaseDecimal].includes(node)) &&
                containsValidation(bounds())) return 'Validated inputs accept values only.';
        }
        if (node === hyperlinkButton) return 'Select one editable cell with content.';
        if (node === noteButton) return currentSheet.canEditNotes ? 'Select one cell.' : 'Notes are read-only.';
        if (node === freezePanes) return 'Select a cell below or to the right of A1.';
        if (kind === 'merge' || kind === 'split' || kind === 'createTable') {
            if (kind === 'split') return 'Select merged cells.';
            if (rangeHasMerges(currentSheet, bounds())) return 'Unmerge the selected cells first.';
            if (overlapsTable(selectionTarget())) return 'Select cells outside a table.';
            if (kind === 'merge') return 'Select at least two cells.';
        }
        if (kind === 'addChart') return 'Select a header row, categories and values.';
        if (kind === 'updateChart' && selectedChart && !chartTargets.get(chartLayer.querySelector('.chart-selected'))?.chart.id)
            return 'Open this chart in Excel to change its settings.';
        if (kind === 'hideRows') return 'Keep at least one row visible.';
        if (kind === 'hideColumns') return 'Keep at least one column visible.';
        if (kind === 'renameTableHeader') return 'Select an editable table header.';
        if (kind === 'clearTableColumnFormula') return 'Select one data cell in a calculated table column.';
        if (tableTools.contains(node) || node === tableToolsButton) return 'Select a cell in a table.';
        if (chartTools.contains(node) || node === chartToolsButton) return 'Select a chart.';
    }

    function workbookNavigation(items) {
        const navigationReason = !sheetNameForm.hidden ? 'Finish naming the worksheet first.'
            : applyingStructure ? 'Wait for the save to finish.' : undefined;
        for (const { name } of workbook.sheets) {
            items.push({
                id: 'sheet:' + name, label: name, description: name === currentSheet.name ? 'Current worksheet' : 'Worksheet',
                aliases: 'go to sheet tab', icon: 'sheet', navigate: true, disabled: !!navigationReason, reason: navigationReason,
                run() {
                    if (sheetNameForm.hidden && switchSheet(name, true) && !edit) grid.focus({ preventScroll: true });
                }
            });
        }
        for (const [key, item] of workbook.namedRanges) {
            items.push({
                id: 'range:' + key, label: item.name, description: namedRangeLocation(item), aliases: 'go to named range',
                icon: 'range', navigate: true, disabled: !!navigationReason, reason: navigationReason,
                run() {
                    const target = workbook.namedRanges.get(key);
                    if (target && sheetNameForm.hidden) goToRange(target.cells, target.sheet);
                }
            });
        }
    }

    function worksheetCommands(items) {
        const sheet = currentSheet.name;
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
                    if (sheetNameForm.hidden && currentSheet?.name === sheet && !action.disabled) action.run();
                }
            });
        }
    }

    function cellCommands(items, target) {
        const visible = hasVisibleSelection() && !selectedChart;
        const blocked = !canOpenInteractiveWorksheetAction() || !!chartDrag || !visible;
        const reason = !canAuthorStructure() ? 'Worksheet editing is unavailable.'
            : !visible ? 'Select visible cells.' : edit ? 'Finish editing the cell first.'
            : blocked ? 'Finish the current action first.' : undefined;
        for (const axis of ['column', 'row']) {
            const index = active[axis];
            const description = axis === 'row' ? 'Row ' + (index + 1) : 'Column ' + columnName(index);
            const fit = visible && canResizeAxis() && !axisResize && !chartDrag;
            items.push({ ...autoFitAction(axis, index), description, icon: axis,
                disabled: !fit, reason: fit ? undefined : reason });
            if (visible && !filterView) for (const action of adjacentUnhideActions(axis, index))
                items.push({ ...action, description, icon: axis, disabled: blocked, reason });
        }
        const clear = clearContentsAction(target);
        items.push({ ...clear, icon: 'delete', aliases: 'erase delete values', disabled: blocked || clear.disabled,
            reason: reason ?? clear.title ?? (clear.disabled ? 'Select cells with editable content.' : undefined) });
        if (filterView) items.push({ id: filterClear.id, label: 'Clear filter view', icon: 'filter',
            disabled: filterClear.disabled, run: clearFilter });
        if (!inputNavigation.hidden) {
            for (const button of [nextInput, previousInput]) {
                items.push({ id: button.id, label: button.getAttribute('aria-label'), icon: 'arrow',
                    shortcut: button === nextInput ? 'Tab' : 'Shift+Tab', disabled: button.disabled,
                    reason: button.disabled ? inputNavigationHelp.textContent : undefined, run: () => button.click() });
            }
        }
    }

    document.addEventListener('editorcommands', ({ detail }) => {
        detail.reason = worksheetCommandReason;
        if (!currentSheet) return;
        const { items, suggested } = detail;
        const target = selectionTarget();
        workbookNavigation(items);
        worksheetCommands(items);
        cellCommands(items, target);

        const control = kind => structureShortcuts.find(button => button.dataset.structureCommand === kind);
        if (readOnlySheet(currentSheet)) suggested.push(findButton, filterButton, 'zoom-in', 'download-copy');
        else if (selectedChart) suggested.push(control('updateChart'), control('positionChart'), control('deleteChart'));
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

    function openChartContextMenu(node, anchor, event) {
        const target = chartTargets.get(node);
        if (!target || !node.isConnected || !canOpenContextMenu()) return;
        selectChart(target.key);
        if (!chartTargetMatches(target)) return;
        const actions = target.chart.id ? ['updateChart', 'positionChart', 'deleteChart'] : ['positionChart', 'deleteChart'];
        openWorksheetContextMenu(anchor, 'Chart actions for ' + target.title, actions
            .map(kind => structureMenuItem(kind, undefined, anchor => openSelectedChartCommand(kind, target, anchor))), event);
    }

    function rangeAddress(first, last) {
        const start = address(first);
        const end = address(last);
        return start === end ? start : start + ':' + end;
    }

    function showStructureMessage(message, saving = false) {
        structureMessage.textContent = message;
        structureMessage.hidden = !message;
        structureMessage.dataset.state = saving ? 'saving' : 'error';
    }

    function visibleStructureInputs() {
        return structureInputs.filter(input => !input.closest('[hidden]'));
    }

    function structureFieldsChanged() {
        return structureDialog.open && visibleStructureInputs().some(input =>
            input.value !== structureDefaults.get(input) || input.validity.badInput);
    }

    function failedStructureCommandIsOpen() {
        return structureDialog.open && recoveryCommand && recoveryCommand.target === structureTarget;
    }

    function updateStructureDraft(event) {
        if (event && !structureMessage.hidden && !applyingStructure && !structureStale && canAuthorStructure()) {
            showStructureMessage('');
        }
        const hadDraft = session.draftDirty;
        session.setDraftDirty(applyingStructure || structureFieldsChanged() ||
            failedStructureCommandIsOpen() && structureDraftSummary() === recoveryCommand.submittedDraft);
        if (hadDraft !== session.draftDirty) updateSaveStatus();
    }

    function structureDraftSummary() {
        const { kind, sheet, first, last, chartTarget } = structureTarget;
        return [
            sheet + ' · ' + rangeAddress(first, last),
            structureCommandLabels[kind],
            ...(kind === 'editName' ? ['Original name: ' + structureTarget.originalName.name] : []),
            ...(kind === 'editRule' ? [ruleLabel(structureTarget.rule)] : []),
            ...(chartTarget ? ['Chart: ' + chartTarget.title] : []),
            ...visibleStructureInputs().map(input => input.name + ': ' + input.value),
        ].join('\n');
    }

    const tableCreateRange = element('structureTableRange');
    const tableCreateHeaders = element('structureTableHeaders');
    const tableCreateName = element('structureTableName');
    const tableRenameInput = element('structureRenameTableName');

    function tableRangeConflict(range, filterOnly = false) {
        if (rangeHasMerges(currentSheet, range)) return 'Choose a range without merged cells.';
        if (!filterOnly && containsValidation(range)) return 'Choose a range outside the validated inputs.';
        if (currentSheet.layout?.tables?.some(({ range: table }) =>
            table.startRow <= range.bottom + 1 && table.endRow >= range.top + 1 &&
            table.startColumn <= range.right + 1 && table.endColumn >= range.left + 1)) {
            return 'Choose a range outside existing tables.';
        }
        return '';
    }

    function hasData(row, column) {
        const key = address({ row, column });
        const draft = pending.get(currentSheet.name)?.get(key);
        if (draft) return draft.value !== '' || draft.formula;
        const cell = currentSheet.cells.get(key);
        return Boolean(cell?.value) || hasFormulaOutput(cell);
    }

    function suggestedTableRange(first, last) {
        if (first.row !== last.row || first.column !== last.column) return rangeAddress(first, last);
        function clearOfObstacles({ top, bottom, left, right }) {
            return top >= 0 && left >= 0 && bottom < rowCount && right < columnCount &&
                !tableRangeConflict({ top, bottom, left, right });
        }
        const { row: top, column: left } = first;
        if (!hasData(top, left)) {
            for (const [rows, columns] of [[2, 2], [2, 1], [1, 2]]) {
                const bottom = top + rows - 1;
                const right = left + columns - 1;
                const range = { top, bottom, left, right };
                if (clearOfObstacles(range) && heightOf(bottom) && widthOf(right) &&
                    ![...populatedPositions(range)].some(({ row, column }) => hasData(row, column))) {
                    return rangeAddress(first, { row: bottom, column: right });
                }
            }
            return address(first);
        }

        // Suggest up to 64 rows and 16 columns. The field can accept any range inside the grid.
        return rangeLabel(dataRegion(first, 64, 16, clearOfObstacles));
    }

    function dataRegion({ row: top, column: left }, maxRows = rowCount, maxColumns = columnCount, allowed) {
        function occupiedBand(top, bottom, left, right) {
            if (top < 0 || bottom >= rowCount || left < 0 || right >= columnCount ||
                allowed && !allowed({ top, bottom, left, right })) return false;
            for (let row = top; row <= bottom; row++) {
                for (let column = left; column <= right; column++) {
                    if (hasData(row, column)) return true;
                }
            }
            return false;
        }
        let bottom = top;
        let right = left;
        while (true) {
            const oldSpan = bottom - top + right - left;
            if (bottom - top + 1 < maxRows && occupiedBand(top - 1, top - 1, left, right)) top--;
            if (bottom - top + 1 < maxRows && occupiedBand(bottom + 1, bottom + 1, left, right)) bottom++;
            // Avoid rescanning empty side columns for every row of a tall filter range.
            if (maxRows === rowCount && oldSpan !== bottom - top + right - left) continue;
            if (right - left + 1 < maxColumns && occupiedBand(top, bottom, left - 1, left - 1)) left--;
            if (right - left + 1 < maxColumns && occupiedBand(top, bottom, right + 1, right + 1)) right++;
            if (oldSpan === bottom - top + right - left) break;
        }
        return { top, bottom, left, right };
    }

    function looksLikeReference(name) {
        const a1 = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(name);
        const a1Column = a1 && [...a1[1].toUpperCase()].reduce((column, letter) =>
            column * 26 + letter.charCodeAt(0) - 64, 0);
        return /^R[0-9]*C[0-9]*$/i.test(name) ||
            a1 && a1Column <= 16384 && Number(a1[2]) >= 1 && Number(a1[2]) <= 1048576;
    }

    function tableNameError(name, current) {
        const tables = workbook.sheets.flatMap(sheet => sheet.layout?.tables ?? []);
        if (!current && tables.length >= 128) return 'This workbook has reached its limit of 128 tables.';
        if (!name) return current ? 'Enter a table name.' : '';
        if (/\s/u.test(name)) return 'Table names cannot contain spaces. Try an underscore instead.';
        if (/^[RC]$/i.test(name)) return 'R and C are reserved. Enter a different table name.';
        if (current && /^(TRUE|FALSE)$/i.test(name)) return 'TRUE and FALSE are reserved. Enter a different table name.';
        if (looksLikeReference(name)) return 'Choose a name that is not a cell reference.';
        if (name.length > 255) return 'Use 255 characters or fewer for the table name.';
        if (!/^[\p{L}_\\]/u.test(name)) return 'Start the table name with a letter, underscore, or backslash.';
        if (!/^[\p{L}_\\][\p{L}\p{M}\p{Nd}_.]*$/u.test(name)) {
            return 'Use only letters, numbers, underscores, and periods after the first character.';
        }
        if (tables.some(table => table !== current && table.name.toUpperCase() === name.toUpperCase())) {
            return 'A table with that name already exists in this workbook.';
        }
        if (rangeNameTaken(name)) return 'A named range already uses that name.';
        return '';
    }

    function tableHeaderError({ top, left, right }) {
        const used = new Map();
        const drafts = pending.get(currentSheet.name);
        for (let column = left; column <= right; column++) {
            const key = address({ row: top, column });
            const cell = currentSheet.cells.get(key);
            const draft = drafts?.get(key);
            const changed = draft && !sameValue(draft, originalEntry(currentSheet, key));
            const value = changed ? draft.value : cell?.value ?? '';
            const formula = changed ? draft.formula : hasFormulaOutput(cell);
            const plain = changed ? !draft.numeric : !cell?.rawType || ['blank', 'string'].includes(cell.rawType);
            if (formula || (value && !plain)) return key + ' needs plain text or a blank cell to be a header.';
            if (!value) {
                if (currentSheet.internalLinks.has(key) || validationAt(currentSheet, key)) {
                    return key + ' cannot be filled with a header. Choose a different range or clear the headers checkbox.';
                }
                continue;
            }
            if (value.length > 255) return 'The header in ' + key + ' must be 255 characters or fewer.';
            const folded = value.toUpperCase();
            if (used.has(folded)) return 'Use different headers in ' + used.get(folded) + ' and ' + key + '.';
            used.set(folded, key);
        }
        return '';
    }

    function tableCreationFields() {
        const name = tableCreateName.value.trim();
        const header = tableCreateHeaders.checked;
        const nameError = tableNameError(name);
        const parts = tableCreateRange.value.split(':').map(part => part.trim());
        if (parts.length > 2 || !parts.every(part => /^\$?[A-Za-z]+\$?[1-9]\d*$/.test(part))) {
            return { nameError, rangeError: 'Enter a cell or range such as C22 or C22:D23.' };
        }
        const [first, last = first] = parts.map(parseAddress);
        if (!first || !last) return { nameError, rangeError: 'Choose cells inside the sheet grid (' + gridRange + ').' };
        const range = { top: first.row, bottom: last.row, left: first.column, right: last.column };
        if (range.top > range.bottom || range.left > range.right) {
            return { nameError, rangeError: 'Enter the top-left cell first, then the bottom-right cell.' };
        }
        let rangeError = tableRangeConflict(range);
        const headerError = !rangeError && header ? tableHeaderError(range) : '';
        if (!rangeError && !headerError) {
            const drafts = pending.get(currentSheet.name);
            for (const { key } of populatedPositions(range)) {
                const draft = drafts?.get(key);
                const formula = draft ? (draft.formula ? draft.value : '') : currentSheet.cells.get(key)?.formula;
                if (formula?.includes('[')) {
                    rangeError = key + ' contains a formula that cannot be included in a new table here. Choose a different range.';
                    break;
                }
            }
        }
        return { name, header, range: rangeAddress(first, last), nameError, rangeError, headerError,
            rows: range.bottom - range.top + 1, columns: range.right - range.left + 1 };
    }

    function showFieldError(field, error, message = element(field.id + 'Error')) {
        if (error) field.setAttribute('aria-invalid', 'true');
        else field.removeAttribute('aria-invalid');
        if (message.textContent !== (error ?? '')) message.textContent = error ?? '';
        message.hidden = !error;
    }

    function rangeNameTaken(name, localSheet) {
        const key = name.toUpperCase();
        if (workbook.namedRanges.has(key)) return true;
        if (localSheet) return workbook.namedRanges.has(namedRangeKey(name, localSheet));
        return workbook.sheets.some(sheet => workbook.namedRanges.has(namedRangeKey(name, sheet.name)));
    }

    function rangeNameError(name, localSheet, previousName) {
        if (name.length > 255) return 'Use 255 characters or fewer.';
        if (!/^[\p{L}_][\p{L}\p{Nd}_.]*$/u.test(name))
            return 'Start with a letter or underscore. Use letters, digits, underscores and periods.';
        if (/^(?:[RC]|TRUE|FALSE)$|^_xl(?:nm|fn|ws|pm)\./i.test(name) || looksLikeReference(name))
            return 'Choose a name other than a cell reference or reserved word.';
        const key = name.toUpperCase();
        if (key === previousName?.toUpperCase()) return;
        if (rangeNameTaken(name, localSheet) || workbook.sheets.some(sheet =>
            sheet.layout?.tables?.some(table => table.name.toUpperCase() === key)))
            return 'A range or table already uses that name.';
    }

    function namedRangeLocation({ sheet, range, local }) {
        return (local ? 'Worksheet' : 'Workbook') + ' · ' + sheet + ' · ' + range;
    }

    function renderNamedRanges() {
        const { sheet, selection, editable } = structureTarget;
        const matches = item => item.sheet === sheet && item.range === selection;
        const names = [...workbook.namedRanges.values()].sort((a, b) =>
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
            const available = () => structureDialog.open && !applyingStructure && !structureStale &&
                !structureFieldsChanged() && !panelReview(structureTarget);
            function visit(editing) {
                if (!available() || (editing && (submittedChanges || !canManageNames()))) return;
                structureDialog.close();
                goToRange(item.cells, item.sheet);
                if (editing && currentSheet.name === item.sheet && canManageNames())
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
                    if (!available() || submittedChanges || !canNameSelection()) return;
                    void runStructure({ kind: 'removeName', sheet, range: selection, name: item.name,
                        ...(item.local && { type: 'sheet' }) }, { dialog: true });
                });
                row.append(remove);
            }
            nameList.append(row);
        }
        nameList.scrollTop = 0;
    }

    function namedRangeFields() {
        const { sheet, originalName, selection } = structureTarget;
        const name = rangeName.value;
        const local = originalName?.local ?? (rangeScope.value === 'sheet');
        const nameError = rangeNameError(name, local && sheet, originalName?.name);
        const command = { sheet, name, ...(local && { type: 'sheet' }) };
        if (!originalName) return { nameError, command: { ...command, kind: 'defineName', range: selection } };
        const cells = rangeAddressInput.value.split(':').map(parseAddress);
        const [start, end = start] = cells;
        if (cells.length > 2 || !start || !end || start.row > end.row || start.column > end.column)
            return { nameError, addressError: 'Enter one cell or rectangle in ' + gridRange + ', such as A2:B10.' };
        const range = rangeAddress(start, end);
        if (range === originalName.range && name === originalName.name) return { nameError };
        return { nameError, command: { ...command, kind: 'editName', range,
            previousName: originalName.name, previousRange: originalName.range } };
    }

    function configureNames(locked) {
        const { editable, originalName } = structureTarget;
        const { nameError, addressError, command } = namedRangeFields();
        showFieldError(rangeName, rangeName.value || originalName ? nameError : '', element('range-name-error'));
        showFieldError(rangeAddressInput, addressError, element('range-address-error'));
        element('range-name-field').hidden = !editable;
        rangeName.disabled = locked || !editable;
        rangeScope.disabled = locked || !editable || Boolean(originalName);
        rangeAddressInput.parentElement.hidden = !originalName;
        rangeAddressInput.disabled = locked || !originalName;
        const unavailable = applyingStructure || structureStale || Boolean(panelReview(structureTarget)) || structureFieldsChanged();
        for (const button of nameList.querySelectorAll('button'))
            button.disabled = unavailable || (locked && button.matches('[data-remove-name], [data-edit-name]'));
        structureApply.hidden = !editable;
        structureApply.disabled ||= !editable || !command || Boolean(nameError || addressError);
        if (originalName) structureApply.textContent = 'Save name';
        if (!editable) structureCancel.textContent = 'Close';
    }

    function dropdownError(text) {
        if (text.length > 255 || text.replaceAll('"', '""').length > 255)
            return 'Use up to 255 characters including line breaks. Double quotes count twice.';
        if (text.split('\n').some(option => !option.trim() || /[,\p{Cc}\ud800-\udfff\ufffe\uffff]/u.test(option)))
            return 'Enter one option per line without blank lines, commas or control characters.';
    }

    function configureDropdown() {
        const { first, last, rule } = structureTarget;
        const changed = dropdownOptions.value !== structureDefaults.get(dropdownOptions);
        const tooLarge = (last.row - first.row + 1) * (last.column - first.column + 1) > validationCellLimit;
        const error = tooLarge ? 'Choose up to 10,000 cells.' : changed ? dropdownError(dropdownOptions.value) : '';
        showFieldError(dropdownOptions, error, element('dropdown-error'));
        removeDropdown.hidden = !rule;
        removeDropdown.disabled = !rule || structureApply.disabled || changed;
        structureApply.textContent = rule ? 'Save dropdown' : 'Create dropdown';
        structureApply.disabled ||= !changed || Boolean(error);
    }

    function prepareValidation(rule) {
        const source = rule?.sourceName ?? '';
        const names = new Set();
        for (const item of workbook.namedRanges.values()) {
            const { name, cells } = item;
            if (resolveNamedRange(name) !== item) continue;
            const [start, end = start] = cells;
            if ((start.row === end.row || start.column === end.column) &&
                Math.max(end.row - start.row, end.column - start.column) < 256) names.add(name);
        }
        if (source) names.add(source);
        validationSource.replaceChildren(new Option('Enter options', ''),
            ...[...names].map(name => new Option('Named range: ' + name, name)));
        prefillStructureInput(validationType, rule?.type ?? 'decimal');
        prefillStructureInput(validationOperator, rule?.operator ?? 'between');
        prefillStructureInput(validationFirst, rule?.choices ? '' : rule?.formula1 ?? rule?.minimum ?? '');
        prefillStructureInput(validationSecond, rule?.choices ? '' : rule?.formula2 ?? rule?.maximum ?? '');
        prefillStructureInput(validationSource, source);
        prefillStructureInput(validationChoices, rule?.literalList ? rule.choices.join('\n') : '');
        validationAllowBlank.checked = rule?.allowBlank ?? true;
        prefillStructureInput(validationAllowBlank, String(validationAllowBlank.checked));
    }

    function validationFields() {
        const type = validationType.value;
        const allowBlank = validationAllowBlank.checked;
        if (type === 'list') {
            const sourceName = validationSource.value;
            if (sourceName) return { validation: { type, allowBlank, sourceName } };
            const text = validationChoices.value;
            const error = dropdownError(text);
            return error ? { field: validationChoices, error } : { validation: { type, allowBlank, choices: text.split('\n') } };
        }
        const operator = validationOperator.value;
        const both = twoValidationBounds(operator);
        for (const field of both ? [validationFirst, validationSecond] : [validationFirst]) {
            if (!validValidationBound(field.value.trim(), type === 'decimal')) {
                return { field, error: type === 'whole' ? 'Enter a whole number with up to 15 digits.' :
                    'Enter a number with up to 15 significant digits. Use a period for decimals.' };
            }
        }
        const formula1 = validationFirst.value.trim();
        const formula2 = validationSecond.value.trim();
        if (both && Number(formula1) > Number(formula2))
            return { field: validationSecond, error: 'The maximum must be at least the minimum.' };
        return { validation: { type, operator, formula1, ...(both && { formula2 }), allowBlank } };
    }

    function configureValidation() {
        const list = validationType.value === 'list';
        const both = twoValidationBounds(validationOperator.value);
        validationOperator.parentElement.hidden = list;
        element('validation-bounds').hidden = list;
        element('validation-first-label').textContent = both ? 'Minimum' : 'Value';
        validationSecond.parentElement.hidden = !both;
        validationSource.parentElement.hidden = !list;
        validationChoices.parentElement.hidden = !list || Boolean(validationSource.value);
        validationAllowBlank.value = String(validationAllowBlank.checked);
        const { rule } = structureTarget;
        const changed = structureFieldsChanged();
        const { field, error } = validationFields();
        for (const input of [validationFirst, validationSecond, validationChoices]) input.removeAttribute('aria-invalid');
        showFieldError(field ?? validationFirst, changed ? error : '', element('validation-error'));
        const help = list ? validationSource.value
            ? 'Use a named row or column of text values.' : 'Use up to 255 characters across all options, without commas.'
            : validationType.value === 'whole' ? 'Enter whole numbers without thousands separators.' :
                'Use a period for decimals and omit thousands separators.';
        structureHelp.textContent = help + (rule?.prompt || rule?.error ? ' Existing prompts and error messages stay unchanged.' : '');
        structureHelp.hidden = false;
        removeValidation.hidden = !rule;
        removeValidation.disabled = !rule || structureApply.disabled || changed;
        structureApply.textContent = rule ? 'Save validation' : 'Add validation';
        structureApply.disabled ||= !changed || Boolean(error);
    }

    function internalDestination(sheet, text) {
        const worksheet = workbook.sheets.find(candidate => candidate.name === sheet);
        if (!worksheet) return { error: 'Choose a visible worksheet.' };
        const position = parseAddress(text);
        if (!position) return { error: 'Enter one cell in ' + gridRange + ', such as B3.' };
        const key = address(position);
        if (!visibleAddressPosition(worksheet, key)) return { error: 'Choose a cell in a visible row and column.' };
        const merge = mergeAt(position, worksheet);
        if (merge && address(merge.anchor) !== key)
            return { error: 'Use ' + address(merge.anchor) + ', the first cell of this merged area.' };
        return { link: { sheet, address: key } };
    }

    function configureHyperlink(link, locked) {
        const internal = hyperlinkKind.value === 'internal';
        const saved = link.internal ?? link.url;
        const readOnly = locked || !link.editable;
        hyperlinkKind.disabled = readOnly || !link.allowWeb || !link.allowInternal;
        hyperlinkUrl.parentElement.hidden = hyperlinkUrl.disabled = internal;
        hyperlinkUrl.readOnly = readOnly;
        element('hyperlink-destination').hidden = !internal;
        hyperlinkSheet.disabled = !internal || readOnly;
        hyperlinkAddress.disabled = !internal;
        hyperlinkAddress.readOnly = readOnly;
        const message = element('hyperlink-error');
        let changed, valid;
        if (internal) {
            const { link: destination, error } = internalDestination(hyperlinkSheet.value, hyperlinkAddress.value);
            showFieldError(hyperlinkAddress, hyperlinkAddress.value && error, message);
            valid = link.allowInternal && !error;
            changed = !link.internal || destination?.sheet !== link.internal.targetSheet ||
                destination?.address !== address(link.internal.target);
        } else {
            valid = link.allowWeb && safeWebAddress(hyperlinkUrl.value);
            changed = hyperlinkUrl.value !== link.url;
            showFieldError(hyperlinkUrl, valid || !hyperlinkUrl.value ? '' :
                'Enter a full HTTP or HTTPS address without spaces or sign-in details.', message);
        }
        const stale = panelReview(structureTarget) || structureStale || conflictRequiresReload || session.recoveryMessage;
        const showSaved = Boolean(saved && !stale && !applyingStructure && !structureFieldsChanged());
        element('hyperlink-actions').hidden = !showSaved;
        openHyperlink.hidden = internal;
        openInternalLink.hidden = !internal;
        openInternalLink.disabled = !internal || !showSaved;
        if (showSaved && link.url) openHyperlink.href = link.url;
        else openHyperlink.removeAttribute('href');
        removeHyperlink.hidden = !link.editable;
        removeHyperlink.disabled = !showSaved || readOnly;
        structureApply.hidden = !link.editable;
        structureApply.textContent = saved ? 'Save link' : 'Add link';
        structureApply.disabled ||= !link.editable || !valid || !changed;
    }

    function configureNote(note, locked) {
        const changed = noteText.value !== structureDefaults.get(noteText);
        const error = noteError(noteText.value);
        const message = element('note-error');
        message.hidden = !changed || !error;
        message.textContent = message.hidden ? '' : error;
        if (message.hidden) noteText.removeAttribute('aria-invalid');
        else noteText.setAttribute('aria-invalid', 'true');
        noteText.readOnly = locked || !note.editable;
        removeNote.hidden = !note.editable || !note.text;
        removeNote.disabled = removeNote.hidden || structureApply.disabled || changed;
        structureApply.hidden = !note.editable;
        structureApply.textContent = 'Save';
        structureApply.disabled ||= !note.editable || Boolean(error) || !changed;
    }

    function chartDataRow(key) {
        const row = element('chart-data-template').content.firstElementChild.cloneNode(true);
        const heading = row.querySelector('strong');
        const color = row.querySelector('input[type="color"]');
        const sheet = row.querySelector('select');
        const range = row.querySelector('input[type="text"]');
        heading.id = 'chart-' + key;
        row.setAttribute('aria-labelledby', heading.id);
        if (key === 'category') color.parentElement.remove();
        else color.id = color.name = heading.id + '-color';
        sheet.id = sheet.name = heading.id + '-sheet';
        range.id = range.name = heading.id + '-range';
        chartFields.append(row);
        return { row, heading, color, sheet, range };
    }

    function prepareChartFields(chart) {
        prefillStructureInput(chartTitle, chart.title ?? '');
        chartLegend.checked = Boolean(chart.legend);
        prefillStructureInput(chartLegend, String(chartLegend.checked));
        chartCategories.row.hidden = !chart.categorySource;
        chartCategories.heading.textContent = 'Categories';
        if (chart.categorySource) prepareSource(chartCategories, chart.categorySource);
        chartSeries.forEach((fields, index) => {
            const series = chart.series[index];
            fields.row.hidden = !series;
            if (!series) return;
            fields.heading.textContent = series.name || 'Series ' + (index + 1);
            prefillStructureInput(fields.color, window.CellBridgeWorkbookCharts.seriesColor(series, index));
            fields.row.querySelector('.chart-source').hidden = !series.source;
            if (series.source) prepareSource(fields, series.source);
        });

        function prepareSource(fields, source) {
            fields.sheet.replaceChildren(...workbook.sheets.map(({ name }) => new Option(name, name)));
            prefillStructureInput(fields.sheet, source.sheet);
            prefillStructureInput(fields.range, source.range);
        }
    }

    function chartChanges(chart) {
        const changes = { id: chart.id };
        const changed = input => input.value !== structureDefaults.get(input);
        if (changed(chartTitle) && chartTitle.value.trim() !== (chart.title ?? '')) changes.title = chartTitle.value.trim();
        if (changed(chartLegend)) changes.legend = chartLegend.checked;
        const categories = changedSource(chartCategories, chart.categorySource);
        if (categories) changes.categorySource = categories;
        const series = [];
        chart.series.forEach((item, index) => {
            const fields = chartSeries[index];
            const source = changedSource(fields, item.source);
            const color = changed(fields.color) ? fields.color.value.toUpperCase() : undefined;
            if (source || color) series.push({ index, color, source });
        });
        if (series.length) changes.series = series;
        if (Object.keys(changes).length === 1) throw new Error('Change a chart setting before applying.');
        return changes;

        function changedSource(fields, original) {
            if (!original || !changed(fields.sheet) && !changed(fields.range)) return;
            const positions = fields.range.value.split(':').map(parseAddress);
            const [start, end = start] = positions;
            if (!fields.sheet.value || positions.length > 2 || !start || !end ||
                start.row > end.row || start.column > end.column || start.row !== end.row && start.column !== end.column ||
                end.row - start.row >= 128 || end.column - start.column >= 128) {
                fields.range.focus();
                throw new Error('Choose up to 128 cells in one row or column for ' + fields.heading.textContent + '.');
            }
            const range = rangeAddress(start, end);
            if (range !== original.range || fields.sheet.value !== original.sheet)
                return { sheet: fields.sheet.value, range };
        }
    }

    const ruleFields = element('rule-fields');
    const ruleList = element('rule-list');
    const removeRule = element('remove-rule');
    const resetRule = element('reset-rule');
    const ruleInput = name => element('rule-' + name);
    const scaleStops = ['minimum', 'midpoint', 'maximum'];

    function ruleLabel(rule) {
        const test = rule.comparison;
        const condition = test ? validationOperators[test.operator] + ' ' + test.first +
            (test.second == null ? '' : ' and ' + test.second) :
            rule.dataBar ? 'Data bar' : rule.colorScale ? 'Color scale' : 'Text equals "' + rule.text + '"';
        return rule.priority + ' · ' + rule.range + ' · ' + condition;
    }

    function prepareRule(rule) {
        structureTarget.rule = rule;
        Object.assign(structureTarget, selectionTarget(rule));
        ruleList.value = String(rule.priority);
        element('structure-selection').textContent = structureTarget.sheet + ' · ' + rule.range;
        const set = (name, value) => prefillStructureInput(ruleInput(name), value);
        function check(name, value) {
            ruleInput(name).checked = Boolean(value);
            set(name, String(Boolean(value)));
        }
        set('range', rule.range);
        set('priority', rule.priority);
        check('stop', rule.stopIfTrue);
        ruleInput('text').parentElement.hidden = ruleInput('text').disabled = rule.text == null;
        ruleInput('comparison').hidden = ruleInput('comparison').disabled = !rule.comparison;
        ruleInput('style').hidden = ruleInput('style').disabled = Boolean(rule.dataBar || rule.colorScale);
        ruleInput('scale').hidden = ruleInput('scale').disabled = !rule.colorScale;
        ruleInput('bar').hidden = ruleInput('bar').disabled = !rule.dataBar;
        if (rule.dataBar) {
            set('bar-color', rule.dataBar.color);
            set('min-length', rule.dataBar.minLength);
            set('max-length', rule.dataBar.maxLength);
        } else if (rule.colorScale) {
            for (const name of scaleStops) {
                const stop = rule.colorScale[name];
                set(name, stop?.kind ?? '');
                set(name + '-value', stop?.value ?? (name === 'midpoint' ? 50 : ''));
                set(name + '-color', stop?.color ?? '#FFEB84');
            }
        } else {
            if (rule.comparison) {
                set('operator', rule.comparison.operator);
                set('first', rule.comparison.first);
                set('second', rule.comparison.second ?? '');
            } else set('text', rule.text);
            check('bold', rule.bold);
            check('italic', rule.italic);
            check('use-fill', rule.fill);
            check('use-color', rule.color);
            set('fill', rule.fill ?? '#C6EFCE');
            set('color', rule.color ?? '#000000');
        }
    }

    function ruleChanges() {
        const original = structureTarget.rule;
        const rule = { id: original.priority };
        const number = name => ruleInput(name).valueAsNumber;
        const color = name => ruleInput(name).value.toUpperCase();
        const invalid = (name, error) => ({ field: ruleInput(name), error });
        const cells = ruleInput('range').value.split(':').map(parseAddress);
        const [start, end = start] = cells;
        if (cells.length > 2 || !start || !end || start.row > end.row || start.column > end.column)
            return invalid('range', 'Enter one cell or rectangle in ' + gridRange + ', such as A2:B10.');
        const range = rangeAddress(start, end);
        const priority = number('priority');
        if (!Number.isInteger(priority) || priority < 1 || priority >= 2147483647)
            return invalid('priority', 'Enter a whole number from 1 to 2147483646.');
        if (priority !== original.priority) rule.priority = priority;
        if (ruleInput('stop').checked !== original.stopIfTrue) rule.stopIfTrue = ruleInput('stop').checked;
        if (original.dataBar) {
            const minLength = number('min-length');
            const maxLength = number('max-length');
            if (!Number.isInteger(minLength) || minLength < 0 || minLength > 100)
                return invalid('min-length', 'Enter a whole percentage from 0 to 100.');
            if (!Number.isInteger(maxLength) || maxLength < minLength || maxLength > 100)
                return invalid('max-length', 'Enter a whole percentage from ' + minLength + ' to 100.');
            const bar = original.dataBar;
            if (minLength !== bar.minLength || maxLength !== bar.maxLength || color('bar-color') !== bar.color.toUpperCase())
                rule.dataBar = { minLength, maxLength, color: color('bar-color') };
        } else if (original.colorScale) {
            const scale = {};
            let changed = false;
            for (const name of scaleStops) {
                const kind = ruleInput(name).value;
                const stop = original.colorScale[name];
                if (!kind) {
                    changed ||= Boolean(stop);
                    continue;
                }
                const item = scale[name] = { kind, color: color(name + '-color') };
                if (kind === 'num' || kind === 'percentile') {
                    item.value = number(name + '-value');
                    if (!Number.isFinite(item.value)) return invalid(name + '-value', 'Enter a numeric ' + name + '.');
                    if (kind === 'percentile' && (item.value < 0 || item.value > 100))
                        return invalid(name + '-value', 'Enter a percentile from 0 to 100.');
                }
                changed ||= !stop || kind !== stop.kind || item.color !== stop.color.toUpperCase() || item.value !== stop.value;
            }
            if (changed) rule.colorScale = scale;
        } else {
            if (original.comparison) {
                const operator = ruleInput('operator').value;
                const first = number('first');
                if (!Number.isFinite(first)) return invalid('first', 'Enter a numeric value.');
                const second = twoValidationBounds(operator) ? number('second') : undefined;
                if (second !== undefined && !Number.isFinite(second)) return invalid('second', 'Enter a numeric maximum.');
                const test = original.comparison;
                if (operator !== test.operator || first !== test.first || second !== test.second)
                    rule.comparison = { operator, first, second };
            } else {
                const text = ruleInput('text').value;
                if (text !== structureDefaults.get(ruleInput('text'))) {
                    if (!text.trim()) return invalid('text', 'Enter text to compare.');
                    if (text.replaceAll('"', '""').length > 510) return invalid('text', 'Enter a shorter text comparison.');
                    rule.text = text;
                }
            }
            for (const name of ['bold', 'italic']) {
                if (ruleInput(name).checked !== Boolean(original[name])) rule[name] = ruleInput(name).checked;
            }
            for (const name of ['color', 'fill']) {
                const value = ruleInput('use-' + name).checked ? color(name) : '';
                if (value !== (original[name] ?? '').toUpperCase()) rule[name] = value;
            }
        }
        return { range, rule, changed: range !== original.range || Object.keys(rule).length > 1 };
    }

    function configureRule() {
        const { rule } = structureTarget;
        for (const input of ruleFields.querySelectorAll('input[type="checkbox"]')) input.value = String(input.checked);
        if (rule.comparison) {
            const both = twoValidationBounds(ruleInput('operator').value);
            ruleInput('first-label').textContent = both ? 'Minimum' : 'Value';
            ruleInput('second').parentElement.hidden = ruleInput('second').disabled = !both;
        }
        if (rule.colorScale) {
            for (const name of scaleStops) {
                const kind = ruleInput(name).value;
                const input = ruleInput(name + '-value');
                input.parentElement.hidden = input.disabled = kind !== 'num' && kind !== 'percentile';
                ruleInput(name + '-color').parentElement.hidden = !kind;
            }
        }
        const { field, error, changed } = ruleChanges();
        for (const input of ruleFields.querySelectorAll('[aria-invalid]')) input.removeAttribute('aria-invalid');
        showFieldError(field ?? ruleInput('range'), error, ruleInput('error'));
        const draft = structureFieldsChanged();
        ruleList.disabled = removeRule.disabled = structureApply.disabled || draft;
        resetRule.disabled = structureApply.disabled || !draft;
        structureApply.disabled ||= Boolean(error) || !changed;
        structureApply.textContent = 'Save rule';
    }

    function chooseRule() {
        if (ruleList.disabled) return;
        const rule = structureTarget.rules.find(rule => rule.priority === Number(ruleList.value));
        if (rule && rule !== structureTarget.rule) prepareRule(rule);
    }
    ruleList.addEventListener('input', chooseRule);
    ruleList.addEventListener('change', chooseRule);
    ruleFields.addEventListener('input', ({ target }) => {
        if (target === ruleInput('color') || target === ruleInput('fill')) ruleInput('use-' + target.name).checked = true;
    });
    resetRule.addEventListener('click', () => {
        prepareRule(structureTarget.rule);
        showStructureMessage('');
        configureStructure();
        ruleList.focus();
    });
    removeRule.addEventListener('click', () => {
        if (!structureDialog.open || structureTarget.kind !== 'editRule' || removeRule.disabled ||
            panelReview(structureTarget) || submittedChanges) return;
        const { sheet, rule } = structureTarget;
        void runStructure({ kind: 'removeRule', sheet, range: '', rule: { id: rule.priority } }, { dialog: true });
    });

    function configureStructure() {
        // Returning focus to the grid can fire a pending change on a field after its panel closed.
        if (!structureTarget) return;
        const { kind, first, last, tableRange, chartTarget } = structureTarget;
        const singleTableCell = tableRange && address(first) === address(last);
        const locked = applyingStructure || structureStale || !canAuthorStructure() ||
            Boolean(chartTarget && !chartTargetMatches(chartTarget));
        for (const fields of structureFields) {
            fields.hidden = !fields.dataset.commands.split(' ').includes(kind);
            fields.disabled = fields.hidden || (locked && kind !== 'defineName' && !structureTarget.link && !structureTarget.note);
        }
        const comparison = element('structure-comparison');
        comparison.hidden = kind !== 'addRule' || element('structure-rule-type').value !== 'comparison';
        comparison.disabled = locked || comparison.hidden;
        let tableInvalid = false;
        let tableDescription = '';
        if (kind === 'renameTable') {
            const name = tableRenameInput.value.trim();
            const error = tableNameError(name, structureTarget.table);
            showFieldError(tableRenameInput, error);
            tableInvalid = Boolean(error) || name === structureTarget.table.name;
        } else if (kind === 'createTable') {
            // Structure drafts track field values, so include the checkbox state in its value.
            tableCreateHeaders.value = String(tableCreateHeaders.checked);
            const { nameError, rangeError, headerError, rows, columns, header } = tableCreationFields();
            showFieldError(tableCreateRange, rangeError);
            showFieldError(tableCreateHeaders, headerError);
            showFieldError(tableCreateName, nameError);
            tableInvalid = Boolean(nameError || rangeError || headerError);
            tableDescription = rows
                ? rows + (rows === 1 ? ' row × ' : ' rows × ') + columns + (columns === 1 ? ' column. ' : ' columns. ') +
                    (header ? 'Blank headers get names such as Column1.' : 'All rows are table data.')
                : 'Enter the cells to include in the table.';
        }
        const descriptions = {
            defineName: workbook.namedRanges.size ? 'Choose a name to go to its range.' : 'Choose where to use the name for this selection.',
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
        structureCancel.textContent = (structureTarget.link ?? structureTarget.note)?.editable === false ? 'Close' : 'Cancel';
        structureApply.textContent = structureCommandLabels[kind];
        structureApply.classList.toggle('worksheet-destructive', kind === 'deleteSheet');
        structureApply.disabled = locked || tableInvalid || Boolean(panelReview(structureTarget)) ||
            (kind === 'deleteSheet' && (!canWriteSheets() || workbook.sheets.length < 2)) ||
            (kind === 'resizeTable' && !tableRange) ||
            (kind === 'setTableColumnFormula' && (!singleTableCell || first.row === tableRange.first.row));
        if (kind === 'updateChart') {
            chartLegend.value = String(chartLegend.checked);
            structureApply.disabled ||= !structureFieldsChanged();
            structureApply.textContent = 'Apply changes';
        }
        if (kind === 'editRule') configureRule();
        if (structureTarget.link) configureHyperlink(structureTarget.link, locked);
        if (structureTarget.note) configureNote(structureTarget.note, locked);
        else removeNote.hidden = true;
        if (kind === 'defineName' || kind === 'editName') configureNames(locked);
        if (kind === 'setDropdown') configureDropdown();
        if (kind === 'setValidation') configureValidation();
        updateStructureDraft();
    }

    function prefillStructureInput(input, value) {
        input.value = value;
        structureDefaults.set(input, input.value);
    }

    function prepareStructureFields() {
        const { kind, first, last, tableRange } = structureTarget;
        if (kind === 'editRule') {
            const rules = structureTarget.rules;
            ruleList.replaceChildren(...rules.map(rule => new Option(ruleLabel(rule), rule.priority)));
            prepareRule(rules.find(rule => conditionalRangeContains(rule, active.row, active.column)) ?? rules[0]);
        } else if (kind === 'defineName' || kind === 'editName') {
            const { originalName } = structureTarget;
            prefillStructureInput(rangeName, originalName?.name ?? '');
            prefillStructureInput(rangeScope, originalName?.local ? 'sheet' : 'workbook');
            prefillStructureInput(rangeAddressInput, originalName?.range ?? '');
            if (originalName) nameList.replaceChildren();
            else renderNamedRanges();
        } else if (kind === 'setDropdown') {
            prefillStructureInput(dropdownOptions, structureTarget.rule?.choices.join('\n') ?? '');
        } else if (kind === 'setValidation') {
            prepareValidation(structureTarget.rule);
        } else if (kind === 'setHyperlink') {
            const { url, internal, allowWeb } = structureTarget.link;
            hyperlinkSheet.replaceChildren(...workbook.sheets.map(({ name }) => new Option(name, name)));
            prefillStructureInput(hyperlinkKind, allowWeb ? 'web' : 'internal');
            prefillStructureInput(hyperlinkUrl, url ?? '');
            prefillStructureInput(hyperlinkSheet, internal?.targetSheet ?? currentSheet.name);
            prefillStructureInput(hyperlinkAddress, internal ? address(internal.target) : '');
        } else if (kind === 'setNote') {
            prefillStructureInput(noteText, structureTarget.note.text ?? '');
        } else if (kind === 'rowHeight' || kind === 'columnWidth') {
            const isRow = kind === 'rowHeight';
            const layout = currentSheet.layout;
            const size = element('structure-size');
            element('structure-size-label').textContent = isRow ? 'Height in points' : 'Width in Excel characters';
            size.max = maximumAxisSize[isRow ? 'row' : 'column'];
            prefillStructureInput(size, isRow
                ? displayedSizes('row')?.[first.row + 1] ?? layout?.defaultRowHeight ?? 15
                : displayedSizes('column')?.[first.column + 1] ?? layout?.defaultColumnWidth ?? 8.43);
        } else if (kind === 'renameTable') {
            prefillStructureInput(tableRenameInput, structureTarget.table.name);
        } else if (kind === 'styleTable' && tableStyles.has(structureTarget.table?.style)) {
            prefillStructureInput(element('structure-table-style'), structureTarget.table.style);
        } else if (kind === 'resizeTable' && tableRange) {
            const resizeEnd = address(first) === address(tableRange.first) && address(first) !== address(last)
                ? last : tableRange.last;
            prefillStructureInput(element('structure-table-range'), rangeAddress(tableRange.first, resizeEnd));
        } else if (kind === 'createTable') {
            prefillStructureInput(tableCreateRange, suggestedTableRange(first, last));
            prefillStructureInput(tableCreateHeaders, String(tableCreateHeaders.checked));
        } else if (kind === 'setTableColumnFormula') {
            prefillStructureInput(element('structure-column-formula'), currentSheet.cells.get(address(first))?.formula ?? '');
        } else if (kind === 'updateChart') {
            prepareChartFields(structureTarget.chartTarget.chart);
        } else if (kind === 'positionChart') {
            const input = element('structure-chart-range');
            const occupied = occupiedChartRange(structureTarget.chartTarget.chart);
            prefillStructureInput(input, rangeAddress(occupied.first, occupied.last));
            input.value = rangeAddress(first, last);
        }
        configureStructure();
    }

    function startStructure(kind, target = selectionTarget(), anchor) {
        if (kind === 'renameTableHeader') {
            if (canOpenWorksheetAction() && finishSelectionEdit() && canEditHeader(address(active)) && beginEdit(editor))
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
            void runStructure({ ...action, sheet: currentSheet.name, range: address(target.first) },
                { tableTarget: { ...target, kind, table } });
            return;
        }
        const range = rangeAddress(target.first, target.last);
        if (kind === 'merge' && !range.includes(':')) {
            setNotice('Select at least two cells to merge.');
            return;
        }
        void runStructure({ kind, sheet: currentSheet.name, range });
    }

    function openStructure(kind, target = selectionTarget(), { chartTarget, anchor } = {}) {
        const cellAction = kind === 'setHyperlink' || kind === 'setNote';
        const names = kind === 'defineName' || kind === 'editName';
        if (!worksheetActionAvailable() || (!cellAction && !names && !canAuthorStructure()) || !finishSelectionEdit()) return;
        if (kind === 'defineName') target = { ...selectionTarget(), editable: canNameSelection() };
        if (kind === 'editRule') {
            const rules = currentSheet.conditionalFormats?.editable;
            if (!rules?.length || selectedChart || filterView || peerRefreshPending || !hasVisibleSelection()) return;
            target = { ...target, rules };
        }
        if (kind === 'setDropdown' || kind === 'setValidation') {
            target = validationTarget(kind === 'setDropdown');
            if (!target) return;
            if (kind === 'setValidation') {
                reveal(active);
                anchor = renderedCell(active) ?? grid;
            }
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
        structureTarget = { ...panelSelection(), anchor, kind, sheet: currentSheet.name, ...target,
            table, tableRange, chartTarget, link, note };
        structureStale = false;
        structureDialog.classList.toggle('note-panel', Boolean(note));
        structureForm.reset();
        element('structure-heading').textContent = kind === 'defineName' ? 'Named ranges' : kind === 'setDropdown' && target.rule ? 'Edit dropdown' :
            (link ?? note)?.label ?? structureCommandLabels[kind];
        element('structure-review').textContent = '';
        element('structure-review').hidden = true;
        element('structure-selection').textContent = kind === 'createTable' || kind === 'deleteSheet' ? currentSheet.name :
            currentSheet.name + ' · ' + (chartTarget?.title ?? rangeAddress(first, last));
        for (const input of structureInputs) structureDefaults.set(input, input.value);
        setNotice();
        showStructureMessage('');
        prepareStructureFields();
        if (note) {
            reveal(active);
            anchor = renderedCell(active) ?? grid;
        }
        anchor ??= renderedCell(active) ?? grid;
        updateDirectLink();
        window.CellBridgePanel.open(structureDialog, names ? namesButton.parentElement : anchor, {
            side: grid.contains(anchor) ? 'right' : 'bottom',
            avoid: names || kind === 'createTable' || kind === 'renameTable' || kind === 'resizeTable'
                ? () => visibleRangeRect(first, last) : undefined,
            keepOpen: () => applyingStructure || structureFieldsChanged() || failedStructureCommandIsOpen()
        });
        updateStructureDraft();
        const input = link ? link.allowWeb ? hyperlinkUrl : hyperlinkAddress :
            structureForm.querySelector('fieldset:not([hidden]) :is(input, select, textarea):enabled');
        const firstName = names ? nameList.querySelector('button:enabled') : null;
        (input ?? firstName ?? structureCancel).focus();
        if (note?.editable) noteText.setSelectionRange(noteText.value.length, noteText.value.length);
        else if (note) noteText.setSelectionRange(0, 0);
        else input?.select?.();
    }

    function structureEdit() {
        const { kind, sheet, first, last, tableRange, chartTarget } = structureTarget;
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
            const error = tableNameError(name, structureTarget.table);
            if (error) throw new Error(error);
            return { kind, sheet, range: address(first), name };
        }
        if (kind === 'createTable') {
            const fields = tableCreationFields();
            const error = fields.rangeError || fields.headerError || fields.nameError;
            if (error) throw new Error(error);
            return { kind, sheet, range: fields.range, header: fields.header, ...(fields.name && { name: fields.name }) };
        }
        const formData = new FormData(structureForm);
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
        if (!structureDialog.open || applyingStructure || structureApply.disabled || !canAuthorStructure() ||
            panelReview(structureTarget) || submittedChanges) return;
        let command;
        try {
            command = structureEdit();
        } catch (error) {
            showStructureMessage(error.message);
            return;
        }
        if ((command.kind === 'rowHeight' || command.kind === 'columnWidth') && keepSizeWithEdits(command.size)) {
            const axis = command.kind === 'rowHeight' ? 'row' : 'column';
            const { first, last } = structureTarget;
            if (recordDimensions(axis, first[axis], last[axis], command.size)) structureDialog.close();
            else showStructureMessage('Resize fewer rows or columns, or save your pending changes first.');
            return;
        }
        void runStructure(command, { dialog: true, chartTarget: structureTarget.chartTarget,
            tableTarget: command.kind === 'renameTable' ? structureTarget : undefined });
    }

    function trimStructureHistory() {
        for (const stack of [undo, redo]) {
            const last = stack.findLastIndex(item => item.restore);
            if (last >= 0) stack.splice(0, last + 1);
        }
    }

    function describeStructure(command, direction = '') {
        const { kind, sheet, range, size, name, type, color, operator, value, header } = command;
        const removedLink = kind === 'removeInternalLink' && structureTarget?.link?.internal;
        const label = kind === 'styleTable' && command.bandedRows != null ? bandingLabel(command.bandedRows)
            : kind === 'freezePanes' && range === 'A1' ? 'Unfreeze panes' : structureCommandLabels[kind];
        const details = [
            sheet + ' · ' + (kind === 'removeRule' ? 'Rule ' + command.rule.id : range),
            direction + label,
            command.link && command.link.sheet + '!' + command.link.address,
            removedLink && removedLink.targetSheet + '!' + address(removedLink.target),
            name,
            size !== undefined && size + (kind === 'rowHeight' ? ' pt' : ' characters'),
            type, color, operator, value?.toString(),
            header != null && (header ? 'Use the first row as headers' : 'No header row')
        ];
        return details.filter(Boolean).join('\n');
    }

    function rangeCommandMatches(command) {
        const { kind, name, sheet, range } = command;
        if (kind === 'setInternalLink') return !internalDestination(command.link.sheet, command.link.address).error;
        if (kind === 'editRule' || kind === 'removeRule') {
            const current = currentSheet.conditionalFormats?.editable.find(rule => rule.priority === command.rule.id);
            return current && !filterView && !peerRefreshPending && !selectedChart &&
                structureTarget.selection === rangeLabel(bounds()) &&
                JSON.stringify(current) === JSON.stringify(structureTarget.rule);
        }
        if (kind === 'defineName' || kind === 'editName' || kind === 'removeName') {
            if (!(kind === 'editName' ? canManageNames() : canNameSelection()) ||
                rangeLabel(bounds()) !== structureTarget.selection) return false;
            const localSheet = command.type === 'sheet' && sheet;
            if (kind !== 'removeName' && rangeNameError(name, localSheet, command.previousName)) return false;
            if (kind === 'defineName') return range === structureTarget.selection;
            const original = command.previousName ?? name;
            const item = workbook.namedRanges.get(namedRangeKey(original, localSheet));
            return item?.sheet === sheet && item.name === original && item.range === (command.previousRange ?? range);
        }
        if (['setDropdown', 'removeDropdown', 'setValidation', 'removeValidation'].includes(kind)) {
            const target = validationTarget(kind === 'setDropdown' || kind === 'removeDropdown');
            return target && structureTarget.selection === rangeLabel(bounds()) &&
                rangeAddress(target.first, target.last) === range &&
                JSON.stringify(target.rule) === JSON.stringify(structureTarget.rule);
        }
        return true;
    }

    // Both the command and its inverse are version-checked saves. Only move a
    // history entry once the server has committed the new workbook revision.
    async function runStructure(command, { dialog = false, transaction, undoing, chartTarget, tableTarget, nameForm = false,
        attempt, headerDraft } = {}) {
        const managingSheets = sheetCommands.has(command.kind);
        const sourceSheet = transaction?.sheet ?? command.sheet;
        const canRun = managingSheets
            ? () => canWriteSheets() && (transaction || writableSheet(sourceSheet))
            : canAuthorStructure;
        if (applyingStructure || !canRun() || (!dialog && worksheetDialogOpen())) return;
        const source = undoing ? undo : redo;
        const submittedDraft = dialog ? structureDraftSummary() : undefined;
        const report = dialog ? showStructureMessage : nameForm ? message => { sheetNameMessage.textContent = message; } : setNotice;
        const editingNote = command.kind === 'setNote' || command.kind === 'removeNote';
        const editingInternalLink = command.kind === 'setInternalLink' || command.kind === 'removeInternalLink';
        if (filterView && !managingSheets && !editingNote && !editingInternalLink &&
            !['freezePanes', 'showGridlines', 'hideGridlines', 'setHyperlink', 'removeHyperlink'].includes(command.kind)) {
            report('Clear the filter view before changing worksheet structure.');
            return;
        }
        const selection = { active, end, sheet: currentSheet.name, left: grid.scrollLeft, top: grid.scrollTop };
        let nextView;
        if (managingSheets) {
            if (transaction) nextView = transaction.selection;
            else if (command.kind === 'moveSheet') nextView = selection;
            else if (command.kind === 'renameSheet' || command.kind === 'duplicateSheet')
                nextView = { ...selection, sheet: command.name };
            else if (command.kind === 'addSheet') nextView = { sheet: command.name };
            else {
                const index = workbook.sheets.indexOf(currentSheet);
                nextView = { sheet: (workbook.sheets[index + 1] ?? workbook.sheets[index - 1]).name };
            }
        }
        let addNameError;
        applyingStructure = true;
        setNotice();
        valueBar.readOnly = true;
        if (dialog) {
            structureCancel.disabled = true;
            showStructureMessage('Saving workbook…', true);
            configureStructure();
        } else {
            structureStale = false;
            if (nameForm) report('Saving workbook…');
            else grid.focus({ preventScroll: true });
            updateStructureDraft();
        }

        updateControls();
        try {
            // An explicit Save on a header is already inside the session's flush.
            const flushed = attempt ? await saveCells(false, attempt) !== false : await session.flush({ explicit: true });
            if (structureStale && !conflictRequiresReload && !session.recoveryMessage) {
                report('The workbook changed while your cell edits were saving. Please review the selection before trying again.');
                return;
            }
            if (!flushed || pending.size || dimensions.size || !canRun() || currentSheet.name !== sourceSheet) {
                report(session.recoveryMessage || saveError || 'Save your cell edits before applying this command.');
                if (session.recoveryMessage || saveError) session.setRecoveryNeeded(true, dialog ? structureDialog : undefined);
                return;
            }
            if (headerDraft && (!canEditHeader(command.range) ||
                currentSheet.cells.get(command.range)?.value !== headerDraft.original.value)) {
                report('The table changed. Copy your header and review the table before renaming it.');
                return;
            }
            if (tableTarget) {
                const { first, table, kind } = tableTarget;
                const current = tableAt(first);
                if (!current || current.name !== table.name ||
                    rangeLabel(gridBounds(current.range)) !== rangeLabel(gridBounds(table.range)) ||
                    !tableActions(current, tableTarget).includes(kind) ||
                    (kind === 'toggleTableBandedRows' && current.showRowStripes !== table.showRowStripes)) {
                    structureStale = dialog;
                    report('The table changed. Review the table before trying again.');
                    return;
                }
                tableTarget.table = current;
            }
            if (dialog && !rangeCommandMatches(command)) {
                structureStale = true;
                report('The range changed. Close this panel and review the selection.');
                return;
            }
            if (dialog && (structureTarget.link || structureTarget.note)) {
                const original = structureTarget.link ?? structureTarget.note;
                const current = editingNote ? selectedNote() : selectedHyperlink();
                if (!current?.editable || current.range !== original.range ||
                    current.url !== original.url || current.text !== original.text ||
                    current.allowWeb !== original.allowWeb || current.allowInternal !== original.allowInternal ||
                    JSON.stringify(current.internal) !== JSON.stringify(original.internal) ||
                    current.value !== original.value || current.formula !== original.formula) {
                    structureStale = true;
                    report('The cell changed. Close this panel and review the ' + (editingNote ? 'note.' : 'link.'));
                    return;
                }
            }
            if (chartTarget && !chartTargetMatches(chartTarget)) {
                report('The chart changed. Select the chart again.');
                return;
            }
            if (transaction && (historyBlocked(transaction) || !workbook.history || source.at(-1) !== transaction)) {
                report('The workbook changed. This action is no longer available.');
                return;
            }

            postingStructure = true;
            session.changed();
            updateControls();
            const { version, csrfToken, history } = workbook;
            const data = await (attempt ?? session).post(async () => indexWorkbook(transaction
                ? await client.restore(version, transaction.restore, csrfToken, history)
                : await client.saveEdit(version, command, csrfToken, history ?? undefined)));
            lastSaveAutomatic = false;
            saveError = '';
            if (transaction) {
                source.pop();
                if (!managingSheets) ({ active, end } = transaction.selection);
            } else redo.length = 0;
            if (data.historyReset) trimStructureHistory();
            if (data.history) {
                const destination = undoing ? redo : undo;
                destination.push({ sheet: nextView?.sheet ?? command.sheet, command, selection, restore: data.history });
            } else {
                undo.length = redo.length = 0;
                setNotice('The workbook was saved, but its undo history is unavailable.');
            }
            copiedRange = undefined;
            showWorkbook(data, editingNote || editingInternalLink, nextView);
            if (data.history && !notice && (command.kind === 'setValidation' || command.kind === 'removeValidation')) {
                const action = transaction ? undoing ? 'Undid validation change' : 'Redid validation change' :
                    command.kind === 'removeValidation' ? 'Removed validation' : 'Saved validation';
                setNotice(action + ' for ' + command.sheet + '!' + command.range + '.');
            }
            if (command.kind === 'freezePanes' && command.range !== 'A1' && command.range === address(active)) reveal(active);
            recoverySheets = recoveryCommand = undefined;
            session.setRecoveryNeeded(false);
            if (dialog) {
                if (command.kind === 'deleteSheet') structureTarget.anchor = undefined;
                structureDialog.close();
            }
            if (nameForm) closeSheetName();
            if (managingSheets && !transaction) tabFor(currentSheet?.name)?.focus({ preventScroll: true });
            return true;
        } catch (error) {
            if (postingStructure && (session.recoveryMessage || error.status === 409)) {
                const direction = transaction ? (undoing ? 'Undo: ' : 'Redo: ') : '';
                recoveryCommand = { target: dialog ? structureTarget : undefined, submittedDraft,
                    summary: ['updateChart', 'editRule', 'editName'].includes(command.kind) && submittedDraft
                        ? submittedDraft : describeStructure(command, direction) };
                session.setRecoveryNeeded(true, dialog ? structureDialog : undefined);
            }
            if (transaction && error.status === 410) source.length = 0;
            if (error.status === 409) {
                conflictRequiresReload = true;
                setNotice('A newer workbook version is available. Reopen the workbook before applying this command.');
            }
            if ((command.kind === 'addSheet' || command.kind === 'duplicateSheet') && !nameForm && !transaction &&
                error.status === 422 && /sheet name.*already in use/i.test(error.message)) {
                addNameError = error.message;
            }
            report(session.recoveryMessage || notice || error.message);
        } finally {
            applyingStructure = postingStructure = false;
            structureCancel.disabled = false;
            if (structureDialog.open) {
                if (!structureStale && !conflictRequiresReload && !session.recoveryMessage) {
                    // A successful preliminary cell save can replace the worksheet object.
                    structureTarget.worksheet = currentSheet;
                    structureTarget.pending = pending;
                }
                configureStructure();
            } else updateStructureDraft();
            updateValueBar();
            session.changed();
            updateControls();
            updateNotice();
            if (nameForm && !sheetNameForm.hidden) sheetNameInput.focus({ preventScroll: true });
            if (addNameError) {
                openSheetName(command.sheet, command.kind === 'addSheet' ? addSheetButton : sheetMenuButton,
                    { kind: command.kind, value: command.name, message: addNameError });
            }
        }
    }

    function changeView(button, kind, range) {
        if (button.disabled || button.closest('[hidden]') || !canOpenWorksheetAction() || !finishSelectionEdit()) return;
        viewToolsButton.setAttribute('aria-expanded', 'false');
        void runStructure({ kind, sheet: currentSheet.name, range });
    }

    freezePanes.addEventListener('click', () => changeView(freezePanes, 'freezePanes', address(active)));
    freezeFirstRow.addEventListener('click', () => changeView(freezeFirstRow, 'freezePanes', 'A2'));
    freezeFirstColumn.addEventListener('click', () => changeView(freezeFirstColumn, 'freezePanes', 'B1'));
    unfreezePanes.addEventListener('click', () => changeView(unfreezePanes, 'freezePanes', 'A1'));
    toggleGridlines.addEventListener('click', () =>
        changeView(toggleGridlines, currentSheet?.layout?.showGridLines === false ? 'showGridlines' : 'hideGridlines', 'A1'));
    setAutoFilter.addEventListener('click', () => changeView(setAutoFilter, 'setAutoFilter', rangeLabel(bounds())));
    removeAutoFilter.addEventListener('click', () => {
        if (currentSheet?.autoFilter) changeView(removeAutoFilter, 'removeAutoFilter', rangeLabel(currentSheet.autoFilter));
    });

    for (const button of structureShortcuts) {
        button.addEventListener('click', () => {
            const kind = button.dataset.structureCommand;
            if (button.disabled || button.closest('[hidden]')) return;
            const panel = button.closest('.editor-tool-panel');
            const anchor = panel ? toolbar.querySelector('[aria-controls="' + panel.id + '"]') : button;
            if (panel) anchor.setAttribute('aria-expanded', 'false');
            if (chartTools.contains(button)) openSelectedChartCommand(kind, undefined, anchor);
            else startStructure(kind, selectionTarget(), anchor);
        });
    }
    namesButton.addEventListener('click', () => openStructure('defineName', selectionTarget(), { anchor: namesButton }));
    for (const input of [rangeName, rangeAddressInput]) {
        input.addEventListener('keydown', event => {
            if (event.key !== 'Enter' || event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
            event.preventDefault();
            if (!event.repeat && !structureApply.disabled) structureForm.requestSubmit(structureApply);
        });
    }
    viewNamesButton.addEventListener('click', () => {
        viewToolsButton.setAttribute('aria-expanded', 'false');
        namesButton.click();
    });
    for (const [button, tool] of [[removeDropdown, 'Dropdown'], [removeValidation, 'Validation']]) {
        button.addEventListener('click', () => {
            if (!structureDialog.open || structureTarget.kind !== 'set' + tool || !structureTarget.rule ||
                button.disabled || panelReview(structureTarget) || submittedChanges) return;
            const { first, last, sheet } = structureTarget;
            void runStructure({ kind: 'remove' + tool, sheet, range: rangeAddress(first, last) }, { dialog: true });
        });
    }
    followSheetLink.addEventListener('click', () => {
        const link = selectedHyperlink()?.internal;
        if (link && !followSheetLink.hidden && worksheetActionAvailable()) followInternalLink(link);
    });
    hyperlinkButton.addEventListener('click', () => openStructure('setHyperlink', selectionTarget(), { anchor: hyperlinkButton }));
    hyperlinkAddress.addEventListener('change', () => {
        const position = parseAddress(hyperlinkAddress.value);
        if (position) hyperlinkAddress.value = address(position);
    });
    noteButton.addEventListener('click', () => openStructure('setNote'));
    noteText.addEventListener('keydown', event => {
        if (event.key !== 'Enter' || !(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey || event.isComposing) return;
        event.preventDefault();
        if (!event.repeat && !noteText.readOnly && !structureApply.disabled) structureForm.requestSubmit(structureApply);
    });
    removeNote.addEventListener('click', () => {
        if (!structureDialog.open || !structureTarget.note?.editable || !structureTarget.note.text ||
            removeNote.disabled || panelReview(structureTarget) || submittedChanges) return;
        void runStructure({ kind: 'removeNote', sheet: structureTarget.sheet, range: structureTarget.note.range }, { dialog: true });
    });
    openInternalLink.addEventListener('click', () => {
        const link = structureTarget?.link?.internal;
        if (!structureDialog.open || !link || openInternalLink.disabled || panelReview(structureTarget) ||
            structureFieldsChanged() || applyingStructure) return;
        structureDialog.close();
        followInternalLink(link);
    });
    removeHyperlink.addEventListener('click', () => {
        const link = structureTarget?.link;
        if (!structureDialog.open || !link?.editable || !(link.url || link.internal) ||
            removeHyperlink.disabled || panelReview(structureTarget) || structureFieldsChanged() || submittedChanges) return;
        const kind = link.internal ? 'removeInternalLink' : 'removeHyperlink';
        void runStructure({ kind, sheet: structureTarget.sheet, range: link.range }, { dialog: true });
    });
    structureForm.addEventListener('submit', applyStructure);
    structureForm.addEventListener('input', updateStructureDraft);
    structureForm.addEventListener('change', updateStructureDraft);
    for (const id of ['structure-chart-type', 'structure-rule-type']) {
        element(id).addEventListener('change', configureStructure);
    }
    for (const field of [tableCreateRange, tableCreateHeaders, tableCreateName, tableRenameInput, element('hyperlink-fields'),
        noteText, element('named-range-fields'), dropdownOptions, element('validation-fields'), chartFields, ruleFields]) {
        field.addEventListener('input', configureStructure);
        field.addEventListener('change', configureStructure);
    }
    structureCancel.addEventListener('click', () => {
        structureDialog.close();
        updateStructureDraft();
    });
    structureDialog.addEventListener('cancel', event => {
        if (applyingStructure) event.preventDefault();
    });
    structureDialog.addEventListener('close', () => {
        if (structureDialog.open) return;
        const target = structureTarget;
        structureTarget = undefined;
        if (target?.kind === 'defineName') nameList.replaceChildren();
        openHyperlink.removeAttribute('href');
        updateStructureDraft();
        session.changed();
        updateControls();
        if (window.CellBridgePanel.redirected(structureDialog) || !target) return;
        if (target.kind === 'deleteSheet') {
            (target.anchor?.isConnected ? target.anchor : tabFor(currentSheet.name))?.focus({ preventScroll: true });
            return;
        }
        const chart = target.chartTarget && chartLayer.querySelector('.chart-selected');
        (chart ? chart.querySelector('.chart-select') : grid).focus({ preventScroll: true });
    });
    saveButton.addEventListener('click', () => session.flush({ explicit: true }));
    undoButton.addEventListener('click', () => applyHistory(true));
    redoButton.addEventListener('click', () => applyHistory(false));
    for (const [property, button] of Object.entries(formatToggles)) {
        button.addEventListener('click', () => toggleFormat(property, button));
    }
    for (const [property, select] of Object.entries(alignments)) {
        select.addEventListener('change', () => {
            if (!select.disabled && alignmentValues[property].includes(select.value)) applyFormat(property, select.value);
            updateFormatControls();
        });
    }
    function bindFormatMenu(button, id, choices, current, choose) {
        function open() {
            if (button.disabled || !finishSelectionEdit()) return;
            const menu = window.CellBridgeMenu;
            if (button.getAttribute('aria-expanded') === 'true') return menu.close(true);
            const sheet = currentSheet.name;
            const selection = rangeLabel(bounds());
            const selected = current();
            menu.open({
                id, anchor: button, label: button.getAttribute('aria-label'),
                items: choices.map(([value, label]) => ({
                    label, icon: value === selected ? '✓' : ' ',
                    run() {
                        if (!button.disabled && sheet === currentSheet?.name && selection === rangeLabel(bounds())) choose(value);
                    }
                })),
                onClose: () => button.setAttribute('aria-expanded', 'false')
            });
            if (menu.isOpen) button.setAttribute('aria-expanded', 'true');
        }
        button.addEventListener('click', open);
        button.addEventListener('keydown', event => {
            if (event.key !== 'ArrowDown' || event.isComposing || event.ctrlKey || event.metaKey) return;
            event.preventDefault();
            open();
        });
    }

    bindFormatMenu(fontMenus.fontName, 'font-name-menu',
        ['Aptos', 'Arial', 'Calibri', 'Cambria', 'Consolas', 'Georgia', 'Times New Roman', 'Verdana'].map(name => [name, name]),
        () => fontInputs.fontName.value, name => applyFormat('fontName', name));
    bindFormatMenu(fontMenus.fontSize, 'font-size-menu',
        [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 36, 48, 72].map(size => [size, size + ' pt']),
        () => Number(fontInputs.fontSize.value), size => applyFormat('fontSize', size));
    bindFormatMenu(currencyButton, 'currency-menu',
        Object.entries(currencyNames).map(([code, name]) => [code, code + ' · ' + name]),
        () => element('currency-code').textContent, currency => applyFormat('numberFormat', { currency }));
    groupDigits.addEventListener('click', () => {
        if (!groupDigits.disabled) applyFormat('numberFormat', { grouped: groupDigits.getAttribute('aria-pressed') !== 'true' });
    });
    for (const [button, step] of [[increaseDecimal, 1], [decreaseDecimal, -1]]) {
        button.addEventListener('click', () => {
            if (!button.disabled) applyFormat('numberFormat', { step });
        });
    }
    for (const [property, input] of Object.entries(fontInputs)) {
        let target;
        function commitFont() {
            const changedSelection = target && (target.sheet !== currentSheet?.name || target.selection !== rangeLabel(bounds()));
            target = undefined;
            delete input.dataset.editing;
            if (changedSelection) {
                updateFormatControls();
                return;
            }
            const size = property === 'fontSize';
            const value = size ? Number(input.value) : input.value.trim();
            if (size ? input.validity.badInput || !validFontSize(value) : !validFontName(value)) {
                setNotice(size ? 'Enter a size from 1 to 409 points, or clear the size to reset it.'
                    : 'Enter a plain font name of up to 128 characters, or clear the name to reset it.');
            } else if (!input.disabled) applyFormat(property, value);
            updateFormatControls();
        }
        input.addEventListener('input', () => {
            target = { sheet: currentSheet.name, selection: rangeLabel(bounds()) };
            input.dataset.editing = 'true';
        });
        input.addEventListener('change', commitFont);
        input.addEventListener('keydown', event => {
            if (event.isComposing) return;
            if (event.altKey && event.key === 'ArrowDown') {
                event.preventDefault();
                fontMenus[property].click();
            } else if (event.key === 'Enter') {
                event.preventDefault();
                commitFont();
                input.select();
            } else if (event.key === 'Escape') {
                target = undefined;
                delete input.dataset.editing;
                updateFormatControls();
            }
        });
        resetFontButtons[property].addEventListener('click', () => applyFormat(property, defaultFormat[property]));
    }
    noFillButton.addEventListener('click', () => {
        if (!noFillButton.disabled) applyFormat('fill', 'none');
    });
    for (const { property, input, button } of colorTools) {
        const applyColor = () => {
            const value = input.value.toUpperCase();
            if (!input.disabled && hexColor.test(value)) applyFormat(property, value);
            updateFormatControls();
        };
        input.addEventListener('change', applyColor);
        button.addEventListener('click', applyColor);
    }
    function updateBorderActions() {
        const stroke = Object.hasOwn(borderStrokes, borderStyle.value);
        borderColor.disabled = borderStyle.disabled || !stroke;
        applyBorder.disabled = borderStyle.disabled || !stroke && borderStyle.value !== 'none';
    }

    function bindFormatInput(input, button, property, parse, message) {
        function commit() {
            if (input.disabled) return;
            const value = parse(input.value);
            if (value === undefined) {
                formatError.textContent = message;
                formatError.hidden = false;
                input.focus();
                return;
            }
            formatError.hidden = true;
            applyFormat(property, value);
        }
        button.addEventListener('click', commit);
        input.addEventListener('input', () => { formatError.hidden = true; });
        input.addEventListener('keydown', event => {
            if (event.key !== 'Enter' || event.isComposing) return;
            event.preventDefault();
            commit();
        });
    }

    // Reset any uncommitted fields when the toolbar opens the panel again.
    formatToolsButton.addEventListener('click', () => updateFormatControls());
    formatToolsButton.addEventListener('keydown', event => {
        if (event.key === 'ArrowDown') updateFormatControls();
    });
    bindFormatInput(numberCodeInput, element('apply-number-code'), 'numberFormat',
        code => validNumberCode(code) ? { numberCode: code } : undefined,
        'Use up to 64 characters and 8 decimal places. Try #,##0.00, 0.0%, 0" kg" or dd mmm yyyy.');
    bindFormatInput(indentInput, element('apply-indent'), 'indent',
        text => text && Number.isInteger(Number(text)) && Number(text) >= 0 && Number(text) <= 250 ? Number(text) : undefined,
        'Enter a whole indent level from 0 to 250.');
    borderEdge.addEventListener('change', () => updateFormatControls(true));
    borderStyle.addEventListener('change', updateBorderActions);
    applyBorder.addEventListener('click', () => {
        const style = borderStyle.value;
        if (applyBorder.disabled || !borderProperties.includes(borderEdge.value)) return;
        if (style === 'none') applyFormat(borderEdge.value, noBorder);
        else if (Object.hasOwn(borderStrokes, style) && hexColor.test(borderColor.value))
            applyFormat(borderEdge.value, { style, color: borderColor.value.toUpperCase() });
    });
    numberFormat.addEventListener('change', () => {
        if (!numberFormat.disabled && numberFormat.value === 'edit-custom') {
            if (formatPanel.hidden) {
                formatToolsButton.focus();
                formatToolsButton.click();
            }
            numberCodeInput.focus();
            numberCodeInput.select();
        } else if (!numberFormat.disabled && (numberFormat.value === 'general' || numberFormat.value === 'date' ||
            decimalPresets.has(numberFormat.value))) {
            applyFormat('numberFormat', numberFormat.value);
        }
        updateFormatControls();
    });
    copyCellsButton.addEventListener('click', copySelection);
    for (const [mode, button] of Object.entries(pasteButtons)) {
        button.addEventListener('click', () => {
            pasteToolsButton.setAttribute('aria-expanded', 'false');
            pasteCopiedCells(mode);
            if (!edit) grid.focus({ preventScroll: true });
        });
    }
    pasteTextButton.addEventListener('click', () => {
        pasteToolsButton.setAttribute('aria-expanded', 'false');
        void pasteSelectionText();
        if (!edit) grid.focus({ preventScroll: true });
    });
    autoSumButton.addEventListener('click', autoSum);
    fillDown.addEventListener('click', () => fillSelection(true));
    fillRight.addEventListener('click', () => fillSelection(false));
    filterButton.addEventListener('click', () => openFilter());
    filterColumn.addEventListener('change', loadFilterValues);
    filterHeader.addEventListener('change', loadFilterValues);
    filterSearch.addEventListener('input', () => {
        const query = filterSearch.value.toLocaleLowerCase();
        filterDraft.matches = filterDraft.values.filter(value => filterLabel(value).toLocaleLowerCase().includes(query));
        filterDraft.selected = new Set(filterDraft.matches);
        renderFilterValues();
    });
    filterAll.addEventListener('change', () => {
        filterDraft.selected = new Set(filterAll.checked ? filterDraft.matches : []);
        renderFilterValues(filterDraft.page);
    });
    element('filter-previous').addEventListener('click', () => renderFilterValues(filterDraft.page - 1));
    element('filter-next').addEventListener('click', () => renderFilterValues(filterDraft.page + 1));
    element('filter-form').addEventListener('submit', event => {
        event.preventDefault();
        if (!filterDialog.open || !filterDraft.selected.size) return;
        const { range, header, column, selected } = filterDraft;
        filterDialog.close();
        filterView = { range, header, column, selected };
        refreshFilter();
    });
    filterClear.addEventListener('click', clearFilter);
    element('filter-reset').addEventListener('click', clearFilter);
    element('filter-cancel').addEventListener('click', () => filterDialog.close());
    filterDialog.addEventListener('close', () => {
        if (filterDialog.open) return;
        filterDraft = undefined;
        filterValues.replaceChildren();
        updateClipboardControls();
        if (!window.CellBridgePanel.redirected(filterDialog)) grid.focus({ preventScroll: true });
    });
    sortAscending.addEventListener('click', () => sortSelection(1));
    sortDescending.addEventListener('click', () => sortSelection(-1));
    sortForm.addEventListener('submit', applySort);
    sortForm.addEventListener('change', configureSort);
    element('sort-cancel').addEventListener('click', () => sortDialog.close());
    sortDialog.addEventListener('close', () => {
        if (sortDialog.open) return;
        sortTarget = undefined;
        updateControls();
        session.changed();
        if (!window.CellBridgePanel.redirected(sortDialog)) grid.focus({ preventScroll: true });
    });
    findButton.addEventListener('click', () => findBar.hidden ? openFind() : closeFind());
    toggleReplace.addEventListener('click', () => showReplace(replaceRow.hidden));
    replaceButton.addEventListener('click', () => replaceMatches(false));
    replaceAll.addEventListener('click', () => replaceMatches(true));
    findText.addEventListener('input', () => {
        indexMatches();
        findCell(1, true);
    });
    findPrevious.addEventListener('click', () => findCell(-1));
    findNext.addEventListener('click', () => findCell(1));
    element('find-close').addEventListener('click', closeFind);
    findBar.addEventListener('keydown', event => {
        if (event.isComposing) return;
        if (event.key === 'Escape') {
            event.preventDefault();
            closeFind();
        } else if (event.target === findText && event.key === 'Enter') {
            event.preventDefault();
            findCell(event.shiftKey ? -1 : 1);
        } else if (event.target === replaceText && event.key === 'Enter') {
            event.preventDefault();
            if (!replaceButton.disabled) replaceMatches(false);
            else findCell(1);
        }
    });
    retry.addEventListener('click', load);
    document.addEventListener('keydown', event => {
        if (event.isComposing || !(event.ctrlKey || event.metaKey) || event.altKey) return;
        const key = event.key.toLowerCase();
        if (worksheetDialogOpen() && ['s', 'f', 'h'].includes(key)) {
            event.preventDefault();
            return;
        }
        if (key === 's') {
            event.preventDefault();
            session.flush({ explicit: true });
        } else if (key === 'f' && currentSheet) {
            event.preventDefault();
            openFind();
        } else if (key === 'h' && event.ctrlKey && currentSheet && !readOnlySheet(currentSheet)) {
            event.preventDefault();
            openFind(true);
        }
    });

    load();
})();
