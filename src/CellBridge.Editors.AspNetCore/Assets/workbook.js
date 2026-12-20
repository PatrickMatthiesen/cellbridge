'use strict';

(() => {
    const rowCount = 10000;
    const columnCount = 128;
    const changeLimit = 1000;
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
    const selection = element('selection');
    const nameBox = element('address');
    const extendButton = element('extend');
    const fillDown = element('fill-down');
    const fillRight = element('fill-right');
    const valueBar = element('value');
    const editor = element('cell-editor');
    const cellChoices = element('cell-choices');
    const saveButton = element('save');
    const structureButton = element('structure');
    const structureDialog = element('structure-dialog');
    const structureForm = element('structure-form');
    const structureCommand = element('structure-command');
    const structureHelp = element('structure-help');
    const structureCancel = element('structure-cancel');
    const structureApply = element('structure-apply');
    const structureMessage = element('structure-message');
    const structureFields = [...structureForm.querySelectorAll('[data-commands]')];
    const undoButton = element('undo');
    const redoButton = element('redo');
    const boldButton = element('bold');
    const italicButton = element('italic');
    const noFillButton = element('no-fill');
    const numberFormat = element('number-format');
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
    const placeholder = element('placeholder');
    const style = getComputedStyle(grid);
    const baseRow = parseFloat(style.getPropertyValue('--row-height'));
    const baseColumn = parseFloat(style.getPropertyValue('--column-width'));
    const baseFont = parseFloat(style.getPropertyValue('--cell-font'));
    let headingHeight = baseRow;
    let rowOffsets;
    let columnOffsets;
    let zoom = 100;
    const headerWidth = parseFloat(style.getPropertyValue('--row-header'));
    const { documentId, apiUrl } = document.body.dataset;
    let client;

    let workbook;
    let currentSheet;
    let active = { row: 0, column: 0 };
    let end = active;
    let edit;
    let displayedChoices;
    let renderedWindow;
    const renderedRows = new Map();
    let paintedRange;
    let paintedActive;
    let frame;
    let dragging = false;
    let pressedLink;
    let extending = false;
    let matches = new Map();
    let matchIndexes = [];
    const renderedFormats = new WeakMap();
    const conditionalStats = new Map();
    let leaveGrid = false;
    let submittedChanges;
    let structureTarget;
    let applyingStructure = false;
    let postingStructure = false;
    let structureStale = false;
    let lastSaveAutomatic = false;
    let saveError = '';
    let conflictRequiresReload = false;
    let notice = '';
    let loadFailed = false;
    let pending = new Map();
    let pendingCalculation;
    let copiedRange;
    const undo = [];
    const redo = [];
    const session = window.CellBridgeSession({ dirty, save });
    const numberPattern = /^[+-]?(?:(?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
    const textOrder = new Intl.Collator(undefined, { sensitivity: 'base' });
    const defaultFormat = { bold: false, italic: false, color: '#000000', fill: 'none', numberFormat: 'general' };
    const tableStyles = new Map([
        ['TableStyleMedium2', { header: '#156082', stripe: '#C0E6F5' }],
        ['TableStyleMedium4', { header: '#196B24', stripe: '#C1F0C8' }],
        ['TableStyleMedium9', { header: '#156082', stripe: '#83CCEB', body: '#C0E6F5' }],
        ['TableStyleLight1', { header: '#FFFFFF', stripe: '#D9D9D9', text: '#000000' }]
    ]);
    const formatProperties = Object.keys(defaultFormat);
    const formatReferences = { fill: ['fillId', 'fillFingerprint'], numberFormat: ['numberFormatId'] };
    const hexColor = /^#[0-9a-f]{6}$/i;
    const serifFonts = /^(?:cambria|georgia|times new roman|garamond|book antiqua|palatino linotype)$/i;
    const monospaceFonts = /^(?:consolas|courier new|lucida console)$/i;
    const fillFingerprintPattern = /^[0-9a-f]{64}$/;
    const decimalPlaces = { minimumFractionDigits: 2, maximumFractionDigits: 2 };
    const numberFormats = {
        number: new Intl.NumberFormat('en-US', { ...decimalPlaces, useGrouping: false }),
        percent: new Intl.NumberFormat('en-US', { ...decimalPlaces, style: 'percent', useGrouping: false }),
        currency: new Intl.NumberFormat('en-US', { ...decimalPlaces, style: 'currency', currency: 'USD' })
    };
    const customNumberFormats = new Map();
    const fontFamilies = new Map();
    const dateEpoch = Date.UTC(1899, 11, 31);
    const dateEpoch1904 = Date.UTC(1904, 0, 1);
    const shortMonths = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const millisecondsPerDay = 86400000;
    const customFormatHelp = 'Custom number formats are preserved. Use Excel to change them.';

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
    const selectionEndVisible = () => end.pasteOrigin ? positionVisible(end) : cellVisible(end);
    const hasVisibleSelection = () => Boolean(currentSheet && cellVisible(active) && selectionEndVisible() &&
        (!end.pasteOrigin || positionVisible(end.pasteOrigin)));
    function bounds() {
        const start = end.pasteOrigin ?? active;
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
        if (end.pasteOrigin) {
            // A covered destination has no rendered cell. Saving must not move Delete to its anchor.
            if (positionVisible(active) && positionVisible(end.pasteOrigin) && positionVisible(end)) return;
            end = active;
        }
        active = anchorAt(active);
        end = anchorAt(end);
        if (hasVisibleSelection()) return;
        const position = nearestVisiblePosition(active);
        active = end = position ? anchorAt(position) : active;
    }

    function offsets(count, start, dimensions, fallback, toPixels) {
        const values = [start];
        for (let index = 0; index < count; index++) {
            const size = dimensions?.[index + 1];
            const pixels = Number.isFinite(size) && size >= 0 ? toPixels(size) : fallback;
            values.push(values[index] + Math.round(pixels * zoom / 100));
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

    function sizeSheet() {
        const layout = currentSheet?.layout;
        // Column widths are stored in units of the Normal font's maximum digit width.
        // Calibri at 11 points uses seven pixels at the editor's default scale.
        const columnPixels = width => Math.floor(width * 7);
        const rowPixels = points => points * 4 / 3;
        const defaultWidth = layout ? columnPixels(layout.defaultColumnWidth ?? 64 / 7) : baseColumn;
        const defaultHeight = layout ? rowPixels(layout.defaultRowHeight ?? 15) : baseRow;
        rowOffsets = offsets(rowCount, headingHeight, layout?.rowHeights, defaultHeight, rowPixels);
        columnOffsets = offsets(columnCount, headerWidth, layout?.columnWidths, defaultWidth, columnPixels);
        sheet.style.width = leftOf(columnCount) + 'px';
        sheet.style.height = topOf(rowCount) + 'px';
        sheet.classList.toggle('no-grid-lines', layout?.showGridLines === false);
        renderCharts();
        columnHeaders.forEach((header, column) => {
            header.hidden = widthOf(column) === 0;
            header.style.flexBasis = widthOf(column) + 'px';
        });
    }

    function renderCharts() {
        const layer = element('workbook-charts');
        const preview = pendingCalculation?.sheets?.get(currentSheet?.name);
        const charts = preview ? preview.charts : currentSheet?.charts;
        const stale = Boolean(pendingCalculation && !preview);
        layer.replaceChildren();
        if (charts?.length) {
            layer.append(window.CellBridgeWorkbookCharts.render(charts, columnOffsets, rowOffsets, zoom, { stale }));
        }
    }

    function setZoom(percent) {
        if (!finishEdit()) return;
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

    const corner = gridItem('corner', 'columnheader');
    corner.setAttribute('aria-label', 'Row numbers');
    corner.setAttribute('aria-colindex', '1');
    headers.append(corner);
    const columnHeaders = columnNames.map((name, column) => {
        const header = gridItem('column-header', 'columnheader', name);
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
            format: originalFormat(workSheet, cellAddress, cell)
        };
    }

    function entryAt(workSheet, cellAddress) {
        return pending.get(workSheet.name)?.get(cellAddress) ?? originalEntry(workSheet, cellAddress);
    }

    function sameValue(first, second) {
        return first.value === second.value && first.formula === second.formula;
    }

    function sameEntry(first, second) {
        return sameValue(first, second) && !formatDifference(first.format, second.format);
    }

    function formatDifference(before, after) {
        let patch;
        for (const property of formatProperties) {
            const references = formatReferences[property];
            if (before[property] === after[property] && !references?.some(reference => before[reference] !== after[reference])) continue;
            (patch ??= {})[property] = after[property];
            for (const reference of references ?? []) patch[reference] = after[reference];
        }
        return patch;
    }

    function applyEntryDifference(before, after, target) {
        const format = formatDifference(before.format, after.format);
        const { value, formula } = sameValue(before, after) ? target : after;
        return { value, formula, format: format ? { ...target.format, ...format } : target.format };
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

    function resetPendingCalculation() {
        const previous = pendingCalculation;
        if (previous) {
            clearTimeout(previous.timer);
            previous.controller.abort();
        }
        pendingCalculation = undefined;
        if (needsPendingCalculation()) {
            const calculation = { controller: new AbortController(), timer: undefined, sheets: undefined };
            pendingCalculation = calculation;
            if (!submittedChanges && !conflictRequiresReload) {
                const base = workbook;
                calculation.timer = setTimeout(() => calculatePending(calculation, base), previewDelay);
            }
        }
        return Boolean(previous?.sheets) || Boolean(previous) !== Boolean(pendingCalculation);
    }

    async function calculatePending(calculation, base) {
        const { signal } = calculation.controller;
        try {
            const changes = cellChanges(pending, base).filter(change => !change.formatOnly);
            const preview = await client.preview(base.version, changes, base.csrfToken, signal);
            if (signal.aborted || preview.version !== base.version) return;
            const sheets = new Map(preview.sheets.map(worksheet => [worksheet.name, {
                cells: new Map(worksheet.cells.map(cell => [cell.address, cell])), charts: worksheet.charts
            }]));
            calculation.sheets = sheets;
        } catch {
            // Preview failures leave saved results stale and pending edits available to save.
            return;
        }
        renderPendingResults(calculation.sheets.get(currentSheet?.name)?.cells.keys());
    }

    function addInvalidatedResults(addresses, previous) {
        if (!currentSheet) return;
        if (Boolean(previous) !== Boolean(pendingCalculation)) {
            for (const cellAddress of currentSheet.resultAddresses) addresses.add(cellAddress);
        }
        for (const cellAddress of previous?.sheets?.get(currentSheet.name)?.cells.keys() ?? []) {
            addresses.add(cellAddress);
        }
    }

    function renderPendingResults(addresses) {
        indexMatches(false);
        refreshVisibleCells(addresses);
        renderCharts();
        if (!dragging) updateSummary(bounds());
        updateFindControls();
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

    function hasFormulaOutput(cell) {
        return cell?.formula != null || Boolean(cell?.calculated) || cell?.resultType != null || cell?.rawType === 'formula';
    }

    function cellDisplay(workSheet, cellAddress) {
        const cell = workSheet.cells.get(cellAddress);
        const original = originalEntry(workSheet, cellAddress);
        const entry = pending.get(workSheet.name)?.get(cellAddress) ?? original;
        const edited = !sameValue(entry, original);
        const formulaOutput = entry.formula || !edited && hasFormulaOutput(cell);
        if (formulaOutput) {
            const result = pendingCalculation ? pendingCalculation.sheets?.get(workSheet.name)?.cells.get(cellAddress)
                : cell?.calculated || cell?.resultType != null ? cell : undefined;
            const raw = result?.value ?? (entry.formula || !pendingCalculation ? entry.value : '');
            return { raw, numeric: result?.resultType === 'number' && isNumber(raw), format: entry.format,
                rawType: result?.resultType ?? 'formula' };
        }
        const raw = entry.value;
        const numeric = edited ? !validationAt(workSheet, cellAddress)?.choices && isEditedNumber(raw)
            : cell?.rawType === 'number' ? raw.trim() !== '' && Number.isFinite(Number(raw))
            : cell?.rawType == null && isNumber(raw);
        return { raw, numeric, format: entry.format, rawType: edited ? null : cell?.rawType };
    }

    function formattedValue({ raw, numeric, format, rawType }, date1904, numberCode) {
        const { numberFormat } = format;
        if (numberFormat === 'date') {
            if (numeric) return displayDate(Number(raw), date1904, raw);
            if (rawType === 'date' && /^\d{4}-\d{2}-\d{2}(?:$|T)/.test(raw)) return raw.slice(0, 10);
        } else if (numeric && Object.hasOwn(numberFormats, numberFormat)) {
            return numberFormats[numberFormat].format(Number(raw) || 0);
        } else if (numeric && numberFormat === 'custom' && numberCode) {
            if (numberCode === 'mmm' || numberCode === 'dd mmm yyyy') {
                const date = displayDate(Number(raw), date1904, '');
                if (!date) return raw;
                const month = shortMonths[Number(date.slice(5, 7)) - 1];
                return numberCode === 'mmm' ? month : date.slice(8, 10) + ' ' + month + ' ' + date.slice(0, 4);
            }
            if (!customNumberFormats.has(numberCode)) {
                const pattern = /^(#,##)?0(?:\.(0{1,8}))?(%|"[^"]{0,32}")?$/.exec(numberCode);
                let custom;
                if (pattern) {
                    const [, grouping, decimals, suffix] = pattern;
                    const digits = decimals?.length ?? 0;
                    const formatter = new Intl.NumberFormat('en-US', {
                        useGrouping: Boolean(grouping), minimumFractionDigits: digits, maximumFractionDigits: digits,
                        style: suffix === '%' ? 'percent' : 'decimal'
                    });
                    custom = { formatter, suffix: suffix?.startsWith('"') ? suffix.slice(1, -1) : '' };
                }
                customNumberFormats.set(numberCode, custom);
            }
            const custom = customNumberFormats.get(numberCode);
            if (custom) return custom.formatter.format(Number(raw)) + custom.suffix;
        }
        return raw;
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

    function readOnlyCell(workSheet, cellAddress) {
        if (readOnlySheet(workSheet)) return true;
        if (workSheet.internalLinks.has(cellAddress)) return true;
        const cell = workSheet.cells.get(cellAddress);
        if (cell) return cell.readOnly;
        if (workSheet.layout?.validatedInputsOnly && !validationAt(workSheet, cellAddress)) return true;
        return rangeIndexContains(workSheet.readOnlyRows, cellAddress);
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
        const exact = Boolean(end.pasteOrigin);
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
        if (changed || force) {
            selection.style.top = topOf(top) + 'px';
            selection.style.left = leftOf(left) + 'px';
            selection.style.width = leftOf(right + 1) - leftOf(left) + 'px';
            selection.style.height = topOf(bottom + 1) - topOf(top) + 'px';
        }
        const activeChanged = !paintedActive || paintedActive.row !== active.row || paintedActive.column !== active.column;
        if (activeChanged) {
            if (paintedActive) renderedCell(paintedActive)?.classList.remove('active');
            renderedCell(active)?.classList.add('active');
            paintedActive = active;
        }
        if (activeChanged || force) {
            cellChoices.style.left = leftOf((activeMerge?.right ?? active.column) + 1) + 'px';
            cellChoices.style.top = topOf(active.row) + 'px';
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
        const firstRow = clamp(indexAt(rowOffsets, grid.scrollTop + headingHeight) - 2, rowCount);
        const lastRow = clamp(indexAt(rowOffsets, grid.scrollTop + grid.clientHeight) + 2, rowCount);
        const firstColumn = clamp(indexAt(columnOffsets, grid.scrollLeft + headerWidth) - 1, columnCount);
        const lastColumn = clamp(indexAt(columnOffsets, grid.scrollLeft + grid.clientWidth) + 1, columnCount);
        const sameColumns = renderedWindow?.firstColumn === firstColumn && renderedWindow.lastColumn === lastColumn;
        if (!force && sameColumns && renderedWindow.firstRow === firstRow && renderedWindow.lastRow === lastRow) return;
        if (force || !sameColumns) {
            renderedRows.clear();
            rows.replaceChildren();
        }
        renderedWindow = { firstRow, lastRow, firstColumn, lastColumn };
        const visibleRows = new Map();
        for (let row = firstRow; row <= lastRow; row++) {
            if (heightOf(row)) visibleRows.set(row, []);
        }
        // A visible merged cell may start above the window or to its left.
        for (const merge of currentSheet.merges) {
            const { anchor, bottom, right } = merge;
            const { row, column } = anchor;
            if (row > lastRow || bottom < firstRow || column > lastColumn || right < firstColumn ||
                !cellVisible(anchor, merge)) continue;
            if (!visibleRows.has(row)) visibleRows.set(row, []);
            visibleRows.get(row).push(merge);
        }
        for (const [row, rendered] of renderedRows) {
            if (visibleRows.has(row)) continue;
            rendered.node.remove();
            renderedRows.delete(row);
        }
        let next = rows.firstElementChild;
        for (const [row, merges] of [...visibleRows].sort(([first], [second]) => first - second)) {
            const showHeader = row >= firstRow && row <= lastRow && heightOf(row) > 0;
            const rendered = renderRow(row, showHeader, merges, firstColumn, lastColumn);
            if (rendered.node !== next) rows.insertBefore(rendered.node, next);
            next = rendered.node.nextElementSibling;
        }
        updateActiveDescendant();
    }

    function renderRow(row, showHeader, merges, firstColumn, lastColumn) {
        let rendered = renderedRows.get(row);
        if (!rendered) {
            const node = gridItem('sheet-row', 'row');
            node.style.top = topOf(row) + 'px';
            node.style.height = heightOf(row) + 'px';
            node.setAttribute('aria-rowindex', row + 2);
            rendered = { node, cells: new Map(), tablePaint: tablePaintForRow(row) };
            renderedRows.set(row, rendered);
        }
        const { node, cells, header, merges: previousMerges } = rendered;
        if (Boolean(header) === showHeader && previousMerges?.length === merges.length &&
            merges.every((merge, index) => previousMerges[index] === merge)) return rendered;
        rendered.merges = merges;
        if (showHeader && !header) {
            const number = gridItem('row-header', 'rowheader', row + 1);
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
            const covering = currentSheet.merges.filter(({ anchor, bottom }) => row >= anchor.row && row <= bottom);
            for (let column = firstColumn; column <= lastColumn; column++) {
                if (widthOf(column) && !covering.some(({ anchor, right }) => column >= anchor.column && column <= right))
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
        return rendered;
    }

    function renderCell(row, column, bottom, right) {
        const cellAddress = address({ row, column });
        const appearance = appearanceAt(cellAddress, row, column);
        const cell = gridItem('cell', 'gridcell');
        const label = gridItem('cell-label', 'presentation');
        cell.append(label);
        cell.id = cellId(cellAddress);
        cell.dataset.row = row;
        cell.dataset.column = column;
        cell.style.left = leftOf(column) + 'px';
        cell.style.width = leftOf(right + 1) - leftOf(column) + 'px';
        cell.style.height = topOf(bottom + 1) - topOf(row) + 'px';
        cell.setAttribute('aria-colindex', column + 2);
        const link = currentSheet.internalLinks.get(cellAddress);
        if (link) {
            cell.classList.add('internal-link');
            cell.title = 'Go to ' + link.targetSheet + '!' + address(link.target);
            cell.setAttribute('aria-description', cell.title + '. Press Enter to open.');
            cell.setAttribute('aria-keyshortcuts', 'Enter');
        }
        if (row !== bottom) cell.setAttribute('aria-rowspan', bottom - row + 1);
        if (column !== right) cell.setAttribute('aria-colspan', right - column + 1);
        if (readOnlyCell(currentSheet, cellAddress)) {
            cell.classList.add('read-only');
            cell.setAttribute('aria-readonly', 'true');
        }
        updateCellContent(cell, label, cellAddress, appearance?.numberCode, row, column);
        applyAppearance(cell, label, appearance);
        const rightEdge = right !== column && appearanceAt(address({ row, column: right }), row, right)?.right;
        const bottomEdge = bottom !== row && appearanceAt(address({ row: bottom, column }), bottom, column)?.bottom;
        if (rightEdge) cell.style.borderRight = rightEdge;
        if (bottomEdge) cell.style.borderBottom = bottomEdge;
        setCellSelected(cell, cellInRange(cell, row, column, paintedRange));
        cell.classList.toggle('active', row === paintedActive.row && column === paintedActive.column);
        cell.classList.toggle('match', matches.has(row * columnCount + column));
        return cell;
    }

    function updateCellContent(cell, label, cellAddress, numberCode, row, column) {
        const display = cellDisplay(currentSheet, cellAddress);
        const text = formattedValue(display, currentSheet.date1904, numberCode);
        if (label.textContent !== text) label.textContent = text;
        cell.classList.toggle('numeric', display.numeric);
        if (currentSheet.conditionalFormats) applyConditionalFormatting(cell, display, row, column);

        const { format } = display;
        const paintedFormat = renderedFormats.get(cell);
        if (format === paintedFormat) return;
        const tablePaint = renderedRows.get(row)?.tablePaint?.find(({ left, right }) => left <= column && column <= right)?.paint;
        const previous = paintedFormat ?? (tablePaint ? undefined : defaultFormat);
        if (format === previous) return;
        const headerColor = tablePaint?.color;
        const original = headerColor && originalFormat(currentSheet, cellAddress, currentSheet.cells.get(cellAddress));
        if (format.bold !== previous?.bold) {
            const headerBold = headerColor && !format.explicitNotBold && format.bold === original.bold;
            cell.style.fontWeight = format.bold || headerBold ? 'bold' : '';
        }
        if (format.italic !== previous?.italic) cell.style.fontStyle = format.italic ? 'italic' : '';
        if (format.color !== previous?.color) {
            const normal = currentSheet.defaultFormat;
            const usesDefaultColor = format.color === normal.color && (!format.hasColor || normal.hasColor);
            const color = headerColor && usesDefaultColor && format.color === original.color ? headerColor : format.color;
            cell.style.color = color === defaultFormat.color ? '' : color;
        }
        if (format.fill !== previous?.fill) {
            const fill = format.fill === 'none' ? tablePaint?.fill : format.fill;
            const filled = hexColor.test(fill);
            cell.classList.toggle('has-fill', filled);
            if (filled) cell.style.setProperty('--cell-fill', fill);
            else cell.style.removeProperty('--cell-fill');
        }
        renderedFormats.set(cell, format);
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
                if (value == null) cell.style.removeProperty(property);
                else cell.style.setProperty(property, value);
            }
        }
        if (bar || cell.classList.contains('has-data-bar')) {
            cell.classList.toggle('has-data-bar', Boolean(bar));
            if (bar) {
                cell.style.setProperty('--data-bar-color', bar.dataBar.color);
                cell.style.setProperty('--data-bar-width', dataBarLength(bar, number) + '%');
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

    function refreshVisibleCells(addresses = []) {
        const rangeRules = currentSheet?.conditionalFormats?.rangeRules;
        if (rangeRules?.length) addresses = includeConditionalRangeCells(addresses, rangeRules);
        for (const cellAddress of addresses) {
            const cell = element(cellId(cellAddress));
            if (!cell) continue;
            const row = Number(cell.dataset.row);
            const column = Number(cell.dataset.column);
            updateCellContent(cell, cell.firstElementChild, cellAddress, appearanceAt(cellAddress, row, column)?.numberCode,
                row, column);
        }
    }

    function appearanceAt(cellAddress, row, column) {
        const { cells, layout } = currentSheet;
        const actual = cells.get(cellAddress);
        const id = actual ? actual.appearanceId : layout?.rowAppearances?.[row + 1] ?? layout?.columnAppearances?.[column + 1];
        return layout?.appearances?.[id ?? 0];
    }

    function applyAppearance(cell, label, appearance) {
        const normal = currentSheet.layout?.appearances?.[0];
        const fontName = appearance?.fontName ?? normal?.fontName;
        const fontSize = appearance?.fontSize ?? normal?.fontSize;
        if (fontName) {
            if (!fontFamilies.has(fontName)) {
                const fallback = serifFonts.test(fontName) ? 'serif' : monospaceFonts.test(fontName) ? 'monospace' : 'Carlito, sans-serif';
                fontFamilies.set(fontName, CSS.escape(fontName) + ', ' + fallback);
            }
            cell.style.fontFamily = fontFamilies.get(fontName);
        }
        if (fontSize) cell.style.fontSize = fontSize * zoom / 100 + 'pt';
        if (!appearance) return;

        if (appearance.underline || appearance.strike) {
            label.style.textDecorationLine = [appearance.underline && 'underline', appearance.strike && 'line-through']
                .filter(Boolean).join(' ');
        }
        if (appearance.horizontal) cell.style.textAlign = appearance.horizontal;
        if (appearance.vertical) cell.dataset.vertical = appearance.vertical;
        if (appearance.wrap) label.classList.add('wrap');
        if (appearance.indent) {
            const side = appearance.horizontal === 'right' ? 'paddingRight' : 'paddingLeft';
            cell.style[side] = appearance.indent * 3 + 'ch';
        }
        for (const edge of ['Top', 'Right', 'Bottom', 'Left']) {
            const stroke = appearance[edge.toLowerCase()];
            if (stroke) cell.style['border' + edge] = stroke;
        }
    }

    function scheduleRender() {
        if (frame) return;
        frame = requestAnimationFrame(() => {
            frame = 0;
            renderGrid();
        });
    }

    function reveal({ row, column }, force = false) {
        const merge = mergeAt({ row, column });
        const left = leftOf(column);
        const top = topOf(row);
        const right = leftOf((merge?.right ?? column) + 1);
        const bottom = topOf((merge?.bottom ?? row) + 1);
        if (left < grid.scrollLeft + headerWidth) grid.scrollLeft = left - headerWidth;
        else if (right > grid.scrollLeft + grid.clientWidth) {
            grid.scrollLeft = Math.min(left - headerWidth, right - grid.clientWidth);
        }
        if (top < grid.scrollTop + headingHeight) grid.scrollTop = top - headingHeight;
        else if (bottom > grid.scrollTop + grid.clientHeight) {
            grid.scrollTop = Math.min(top - headingHeight, bottom - grid.clientHeight);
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
        for (const { key } of populatedPositions(range)) {
            const cell = currentSheet.cells.get(key);
            yield cell && !hasFormulaOutput(cell) && !changes?.has(key) ? cell.value : cellDisplay(currentSheet, key).raw;
        }
    }

    function updateSummary(range) {
        const { top, bottom, left, right } = range;
        element('summary').textContent = !hasVisibleSelection() || (top === bottom && left === right)
            ? '' : workbookSummary(selectedValues(range));
    }

    function updateFormatControls() {
        const visible = hasVisibleSelection();
        const format = visible ? entryAt(currentSheet, address(active)).format : defaultFormat;
        const selection = { ...format };
        let disabled = !visible || readOnlySheet(currentSheet);
        let custom = false;
        let hasFill = false;
        let hasNoFill = false;
        function observe(entry) {
            custom ||= entry.numberFormat === 'custom';
            hasFill ||= entry.fill !== 'none';
            hasNoFill ||= entry.fill === 'none';
            for (const property of formatProperties) {
                if (selection[property] !== entry[property]) selection[property] = 'mixed';
            }
        }
        if (visible) {
            const range = bounds();
            const { top, bottom, left, right } = range;
            const { cells, rowFormats, columnFormats } = currentSheet;
            const countsByRow = new Map();
            const countsByColumn = new Uint32Array(right - left + 1);
            disabled ||= Boolean(currentSheet.layout?.validatedInputsOnly || currentSheet.validations?.some(rule =>
                rule.ranges.some(({ startRow, endRow, startColumn, endColumn }) =>
                    startRow <= bottom + 1 && endRow > top && startColumn <= right + 1 && endColumn > left)));
            let populated = 0;
            for (const { key, row, column } of populatedPositions(range)) {
                observe(entryAt(currentSheet, key).format);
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

        boldButton.disabled = italicButton.disabled = noFillButton.disabled = disabled;
        boldButton.setAttribute('aria-pressed', selection.bold);
        italicButton.setAttribute('aria-pressed', selection.italic);
        noFillButton.setAttribute('aria-pressed', hasFill && hasNoFill ? 'mixed' : hasNoFill);
        numberFormat.value = selection.numberFormat;
        numberFormat.disabled = disabled || custom;
        numberFormat.title = custom ? customFormatHelp : 'Number format';
        numberFormat.setAttribute('aria-label', custom ? 'Number format. ' + customFormatHelp : 'Number format');
        for (const { property, label, fallback, wrapper, button, input } of colorTools) {
            const selected = selection[property];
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
        if (!currentSheet) return;
        const range = bounds();
        const { top, bottom, left, right } = range;
        const first = address({ row: top, column: left });
        const last = address({ row: bottom, column: right });
        const cellAddress = address(active);
        const visible = hasVisibleSelection();
        const entry = visible ? entryAt(currentSheet, cellAddress) : { value: '', formula: false };
        const readOnly = !visible || readOnlyCell(currentSheet, cellAddress);
        const validation = readOnly ? undefined : validationAt(currentSheet, cellAddress);
        if (document.activeElement !== nameBox) nameBox.value = first === last ? first : first + ':' + last;
        if (edit?.input !== valueBar) valueBar.value = edit?.input.value ?? entry.value;
        valueBar.setAttribute('aria-label', visible ? 'Formula or value for ' + cellAddress : 'Formula or value');
        valueBar.readOnly = edit?.input === editor || readOnly;
        valueBar.inputMode = validation?.minimum >= 0 ? 'numeric' : 'text';
        const cellState = element('cell-state');
        cellState.textContent = !visible ? 'No visible cell selected.' : readOnly ? 'Read-only cell' : validation?.prompt ?? (validation?.choices
            ? 'Choose a value from the list.'
            : validation ? 'Enter a whole number between ' + validation.minimum + ' and ' + validation.maximum + '.'
                : (edit?.formula ?? entry.formula) ? 'Formula' : '');
        for (const input of [valueBar, editor]) {
            if (validation) input.setAttribute('aria-describedby', 'cell-state');
            else input.removeAttribute('aria-describedby');
        }
        updateCellChoices(validation, cellAddress, entry.value);
        extendButton.disabled = !visible;
        autoSumButton.disabled = !visible || readOnlySheet(currentSheet) || currentSheet.layout?.validatedInputsOnly === true;
        sortAscending.disabled = sortDescending.disabled = autoSumButton.disabled || top === bottom;
        fillDown.disabled = autoSumButton.disabled || top === bottom;
        fillRight.disabled = autoSumButton.disabled || left === right;
        updateFindControls();
    }

    function updateCellChoices(validation, cellAddress, value) {
        const rule = edit ? undefined : validation?.choices && validation;
        cellChoices.hidden = !rule;
        if (!rule) return;
        if (displayedChoices !== rule) {
            const options = rule.choices.map(choice => new Option(choice, choice));
            if (rule.allowBlank) options.unshift(new Option('Clear cell', ''));
            cellChoices.replaceChildren(...options);
            displayedChoices = rule;
        }
        cellChoices.value = value;
        cellChoices.setAttribute('aria-label', 'Choose value for ' + cellAddress);
    }

    cellChoices.addEventListener('change', () => {
        setNotice();
        if (!record([{ address: address(active), entry: { value: cellChoices.value, formula: false } }])) updateValueBar();
        grid.focus({ preventScroll: true });
    });

    function updateNotice() {
        const message = session.recoveryMessage || notice || saveError;
        element('notice').hidden = !message;
        const text = element('notice-text');
        if (text.textContent !== message) text.textContent = message;
        retry.hidden = !loadFailed;
    }

    function setNotice(message = '') {
        notice = message;
        updateNotice();
    }

    function editChanged() {
        return Boolean(edit && !sameValue(edit, edit.original));
    }

    function dirty() {
        return Boolean(submittedChanges) || postingStructure || pending.size > 0 || editChanged();
    }

    function updateControls() {
        const changed = dirty();
        const canEdit = Boolean(workbook?.canEdit);
        saveButton.disabled = applyingStructure || !changed || !canEdit || conflictRequiresReload || Boolean(session.recoveryMessage);
        structureButton.disabled = !canAuthorStructure() || applyingStructure || Boolean(submittedChanges);
        undoButton.disabled = !canEdit || (!undo.length && !editChanged());
        redoButton.disabled = !canEdit || !redo.length;
        findButton.disabled = !currentSheet;
        const [state, label] = submittedChanges || postingStructure ? ['saving', 'Saving…']
            : loadFailed ? ['error', 'Load failed']
            : !workbook ? ['loading', 'Loading workbook…']
            : session.recoveryMessage || conflictRequiresReload ? ['error', 'Reload required']
            : !canEdit ? ['read-only', 'View only']
            : saveError && changed ? ['error', 'Save failed']
            : changed ? ['unsaved', 'Unsaved changes']
            : readOnlySheet(currentSheet) ? ['read-only', 'View only']
            : ['saved', lastSaveAutomatic ? 'Autosaved' : 'Saved'];
        if (status.dataset.state !== state) {
            status.dataset.state = state;
            status.textContent = label;
        }
    }

    function select(position, extend = false, scroll = true) {
        position = anchorAt(position);
        if (!cellVisible(position)) return;
        end = position;
        if (!extend || !hasVisibleSelection()) active = position;
        showSelection(scroll ? position : null);
    }

    function showSelection(position) {
        setExtending(false);
        if (position) reveal(position);
        renderSelection();
        updateActiveDescendant();
        updateValueBar();
    }

    function renderTabs() {
        const names = workbook.sheets.map(worksheet => worksheet.name);
        const buttons = Array.from(tabs.children);
        if (buttons.length !== names.length || buttons.some((button, index) => button.textContent !== names[index])) {
            tabs.replaceChildren(...names.map(name => {
                const button = document.createElement('button');
                button.type = 'button';
                button.textContent = name;
                button.addEventListener('click', () => switchSheet(name));
                return button;
            }));
        }
        for (const button of tabs.children) {
            button.setAttribute('aria-pressed', button.textContent === currentSheet?.name);
        }
    }

    function refreshSheet() {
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
        sizeSheet();
        const previous = active;
        if (currentSheet) reconcileSelection();
        indexMatches();
        renderTabs();
        renderSelection(true);
        if (active !== previous && hasVisibleSelection()) reveal(active, true);
        else renderGrid(true);
        updateValueBar();
    }

    function switchSheet(name) {
        if (structureDialog.open) return false;
        if (currentSheet?.name === name) return true;
        if (!finishEdit()) return false;
        currentSheet = workbook.sheets.find(worksheet => worksheet.name === name);
        active = { row: 0, column: 0 };
        end = active;
        grid.scrollTo(0, 0);
        setNotice();
        refreshSheet();
        updateControls();
        return true;
    }

    function followInternalLink(link) {
        if (!finishEdit() || !switchSheet(link.targetSheet)) return;
        leaveGrid = false;
        select(link.target);
        grid.focus({ preventScroll: true });
    }

    function cellChange(sheetName, cellAddress, entry, original) {
        const formatOnly = sameValue(entry, original);
        const format = formatDifference(original.format, entry.format);
        if (format?.numberFormat === 'custom') {
            delete format.numberFormat;
            delete format.numberFormatId;
        }
        const change = { sheet: sheetName, address: cellAddress, value: formatOnly ? '' : entry.value };
        if (format && Object.keys(format).length) change.format = format;
        if (formatOnly) {
            if (!change.format) return;
            change.formatOnly = true;
        } else if (entry.formula) change.formula = true;
        return change;
    }

    function cellChanges(changedSheets, base) {
        const changes = [];
        for (const [sheetName, cells] of changedSheets) {
            const worksheet = base.sheets.find(sheet => sheet.name === sheetName);
            for (const [cellAddress, entry] of cells) {
                const change = cellChange(sheetName, cellAddress, entry, originalEntry(worksheet, cellAddress));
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

    function acknowledgeNumberFormats(savedWorkbook) {
        const acknowledged = new Map();
        for (const { sheet, address, format } of cellChanges(submittedChanges, workbook)) {
            if (!format?.numberFormat || format.numberFormat === 'general' || format.numberFormatId !== undefined) continue;
            const worksheet = savedWorkbook.sheets.find(worksheet => worksheet.name === sheet);
            if (!worksheet) continue;
            const saved = originalEntry(worksheet, address).format;
            if (saved.numberFormat !== format.numberFormat || saved.numberFormatId === undefined) continue;
            if (!acknowledged.has(sheet)) acknowledged.set(sheet, new Map());
            acknowledged.get(sheet).set(address, saved);
        }
        if (!acknowledged.size) return;

        for (const transaction of [...undo, ...redo]) {
            const cells = acknowledged.get(transaction.sheet);
            if (!cells) continue;
            for (const change of transaction.changes) {
                const saved = cells.get(change.address);
                if (!saved) continue;
                // Keep the assigned ID when history returns to the saved preset.
                for (const key of ['previous', 'entry']) {
                    const snapshot = change[key];
                    if (snapshot.format.numberFormat === saved.numberFormat && snapshot.format.numberFormatId === undefined) {
                        change[key] = { ...snapshot, format: { ...snapshot.format, numberFormatId: saved.numberFormatId } };
                    }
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
            const change = cellChange(worksheet.name, cellAddress, entry, submitted ?? originalEntry(worksheet, cellAddress));
            size = change ? requestEncoder.encode(JSON.stringify(change)).length : 0;
            sizes.set(entry, size);
        }
        return size;
    }

    function fitsSaveRequest(changes, base = workbook, baseChanges) {
        let changeCount = 0;
        for (const cells of changes.values()) changeCount += cells.size;
        if (changeCount > changeLimit) return false;
        let bytes = requestEnvelopeSizes.get(base);
        if (bytes === undefined) {
            bytes = requestEncoder.encode(JSON.stringify({ version: base.version, changes: [] })).length;
            requestEnvelopeSizes.set(base, bytes);
        }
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

    function applyChanges(worksheet, values) {
        const modified = new Map(pending.get(worksheet.name));
        for (const { address: cellAddress, entry } of values) {
            if (readOnlyCell(worksheet, cellAddress)) {
                setNotice('Cell ' + cellAddress + ' is read-only. The edit could not be applied.');
                return false;
            }
            const validation = validationAt(worksheet, cellAddress);
            if (validation) {
                const previous = entryAt(worksheet, cellAddress);
                const { value, formula } = entry;
                const accepted = !formula && (value === '' ? validation.allowBlank : validation.choices
                    ? validation.choices.includes(value)
                    : isEditedNumber(value) && Number.isInteger(Number(value)) &&
                        Number(value) >= validation.minimum && Number(value) <= validation.maximum);
                if (!accepted || formatDifference(previous.format, entry.format)) {
                    const message = validation.error ?? (validation.choices ? 'Choose a value from the list.'
                        : 'Enter a whole number between ' + validation.minimum + ' and ' + validation.maximum + '.');
                    setNotice(cellAddress + ': ' + message);
                    return false;
                }
            }
            const original = originalEntry(worksheet, cellAddress);
            if (entry.formula && !sameValue(entry, original) && rangeIndexContains(worksheet.tableInputRows, cellAddress)) {
                setNotice(cellAddress + ': Enter a value. To calculate a whole column, choose Structure and Set calculated column formula.');
                return false;
            }
            if (sameEntry(entry, original)) modified.delete(cellAddress);
            else modified.set(cellAddress, entry);
        }
        const next = new Map(pending);
        if (modified.size) next.set(worksheet.name, modified);
        else next.delete(worksheet.name);
        if (!fitsSaveRequest(next) || (submittedChanges && !fitsSaveRequest(changesAfterSave(next), workbook, submittedChanges))) {
            setNotice(requestLimitMessage);
            return false;
        }
        const valuesChanged = values.some(({ address, entry }) => !sameValue(entry, entryAt(worksheet, address)));
        pending = next;
        const addresses = new Set(values.map(change => change.address));
        const previousCalculation = pendingCalculation;
        if (valuesChanged && resetPendingCalculation()) {
            addInvalidatedResults(addresses, previousCalculation);
            renderCharts();
        }
        if (!pending.size && !conflictRequiresReload) saveError = '';
        indexMatches();
        refreshVisibleCells(addresses);
        updateValueBar();
        updateNotice();
        return true;
    }

    function record(values) {
        if (structureDialog.open || (!edit && !hasVisibleSelection())) return false;
        const changes = [];
        for (const change of values) {
            if (!change) return false;
            const previous = entryAt(currentSheet, change.address);
            const entry = { ...change.entry, format: change.entry.format ?? previous.format };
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
        undo.push({ sheet: currentSheet.name, changes });
        redo.length = 0;
        updateControls();
        if (!edit) session.changed();
        return true;
    }

    function applyHistory(undoing) {
        if (!workbook?.canEdit || !finishEdit()) return;
        const source = undoing ? undo : redo;
        const transaction = source.at(-1);
        if (!transaction || !switchSheet(transaction.sheet)) return;
        setNotice();
        const restored = applyChanges(currentSheet, transaction.changes.map(({ address, previous, entry }) => ({
            address,
            entry: applyEntryDifference(undoing ? entry : previous, undoing ? previous : entry, entryAt(currentSheet, address))
        })));
        if (!restored) return;
        source.pop();
        (undoing ? redo : undo).push(transaction);
        updateControls();
        session.changed();
    }

    function applyFormat(property, value) {
        if (readOnlySheet(currentSheet) || !finishEdit()) return false;
        setNotice();
        return record(formatChanges(property, value));
    }

    function* formatChanges(property, value) {
        for (const cellAddress of selectedAddresses(bounds())) {
            const entry = entryAt(currentSheet, cellAddress);
            if (readOnlyCell(currentSheet, cellAddress) || validationAt(currentSheet, cellAddress)) {
                setNotice('The selection includes read-only cell ' + cellAddress + '.');
                yield null;
                return;
            }
            if (property === 'numberFormat' && entry.format.numberFormat === 'custom') {
                setNotice(customFormatHelp);
                yield null;
                return;
            }
            if (entry.format[property] === value) continue;
            const format = { ...entry.format, [property]: value };
            for (const reference of formatReferences[property] ?? []) delete format[reference];
            yield { address: cellAddress, entry: { ...entry, format } };
        }
    }

    function toggleFormat(property, button) {
        if (!button.disabled) applyFormat(property, button.getAttribute('aria-pressed') !== 'true');
    }

    function beginEdit(input, replacement) {
        if (structureDialog.open || !hasVisibleSelection()) return false;
        const cellAddress = address(active);
        if (readOnlyCell(currentSheet, cellAddress)) return false;
        const original = { ...entryAt(currentSheet, cellAddress) };
        original.value = original.value.replace(/\r\n?/g, '\n');
        const value = replacement ?? original.value;
        const formula = replacement === undefined ? original.formula : value.startsWith('=');
        edit = { input, original, address: cellAddress, value, formula };
        input.value = value;
        if (input === editor) {
            reveal(active);
            const merge = mergeAt(active);
            editor.style.top = topOf(active.row) + 'px';
            editor.style.left = leftOf(active.column) + 'px';
            editor.style.width = leftOf((merge?.right ?? active.column) + 1) - leftOf(active.column) + 'px';
            editor.style.height = topOf((merge?.bottom ?? active.row) + 1) - topOf(active.row) + 'px';
            editor.inputMode = validationAt(currentSheet, cellAddress)?.minimum >= 0 ? 'numeric' : 'text';
            editor.setAttribute('aria-label', 'Edit ' + cellAddress);
            editor.hidden = false;
            editor.focus({ preventScroll: true });
            editor.setSelectionRange(editor.value.length, editor.value.length);
        }
        setNotice();
        updateValueBar();
        updateControls();
        if (editChanged()) session.changed();
        return true;
    }

    function finishEdit(cancel = false) {
        if (!edit) return true;
        const { address: cellAddress, value, formula } = edit;
        if (!cancel && editChanged()) {
            if (value.length > cellLengthLimit) {
                setNotice('A cell can contain up to 32,767 characters.');
                return false;
            }
            if (!record([{ address: cellAddress, entry: { value, formula } }])) return false;
        }
        edit = null;
        editor.hidden = true;
        setNotice();
        updateValueBar();
        updateControls();
        session.changed();
        return true;
    }

    function positionFromEvent(event) {
        const cell = event.target.closest('.cell');
        return cell ? { row: Number(cell.dataset.row), column: Number(cell.dataset.column) } : null;
    }

    function setExtending(enabled) {
        if (extending === enabled) return;
        extending = enabled;
        extendButton.setAttribute('aria-pressed', enabled);
        element('extend-help').hidden = !enabled;
    }

    extendButton.addEventListener('click', () => {
        if (!finishEdit()) return;
        setExtending(!extending);
        grid.focus({ preventScroll: true });
    });

    const invalidRange = 'Enter a cell or range within ' + gridRange + ', such as B2 or A1:C10.';
    nameBox.addEventListener('focus', () => nameBox.select());
    nameBox.addEventListener('blur', () => {
        nameBox.removeAttribute('aria-invalid');
        if (notice === invalidRange) setNotice();
        updateValueBar();
    });
    nameBox.addEventListener('keydown', event => {
        if (event.isComposing || !['Enter', 'Escape'].includes(event.key)) return;
        event.preventDefault();
        if (event.key === 'Enter') {
            const cells = nameBox.value.split(':').map(parseAddress);
            if (cells.length > 2 || cells.some(cell => !cell)) {
                nameBox.setAttribute('aria-invalid', 'true');
                setNotice(invalidRange);
                nameBox.select();
                return;
            }
            if (!finishEdit()) return;
            setNotice();
            // Keep explicitly entered hidden coordinates available for row and column sizing.
            const namedPosition = position => positionVisible(position) ? anchorAt(position) : position;
            active = namedPosition(cells[0]);
            end = namedPosition(cells.at(-1));
            showSelection(active);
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
    grid.addEventListener('mousedown', event => {
        pressedLink = null;
        const position = positionFromEvent(event);
        if (event.button !== 0 || !position) return;
        event.preventDefault();
        if (!event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey && !extending) {
            const link = currentSheet.internalLinks.get(address(position));
            if (link) pressedLink = { link, position, deferSelection: Boolean(edit) };
        }
        // Committing a draft redraws the cells. Keep the click target in place until activation.
        if (pressedLink?.deferSelection) {
            dragging = true;
            return;
        }
        if (!finishEdit()) return;
        leaveGrid = false;
        dragging = true;
        select(position, event.shiftKey || extending, false);
        grid.focus({ preventScroll: true });
    });
    grid.addEventListener('mousemove', event => {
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
        if (!dragging) return;
        dragging = false;
        updateSelectionDetails();
    }

    document.addEventListener('mouseup', finishDrag);
    window.addEventListener('blur', finishDrag);
    // Touch and assistive activation can send a click without a preceding mouse event.
    grid.addEventListener('click', event => {
        const startingLink = pressedLink;
        pressedLink = undefined;
        const position = positionFromEvent(event);
        if (!position) return;
        const link = currentSheet.internalLinks.get(address(position));
        const directActivation = event.detail === 0 || event.pointerType === 'touch';
        const activatesLink = startingLink === undefined ? directActivation :
            startingLink?.link === link && (directActivation || event.detail === 1);
        if (event.button === 0 && link && activatesLink &&
            !event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey && !extending) {
            event.preventDefault();
            followInternalLink(link);
            return;
        }
        if (!directActivation || (position.row === end.row && position.column === end.column && !extending)) return;
        if (!finishEdit()) return;
        leaveGrid = false;
        select(position, event.shiftKey || extending, false);
        grid.focus({ preventScroll: true });
    });
    grid.addEventListener('dblclick', event => {
        if (positionFromEvent(event) && finishEdit()) beginEdit(editor);
    });

    valueBar.addEventListener('focus', () => {
        if (edit?.input === valueBar || !finishEdit()) return;
        beginEdit(valueBar);
    });
    for (const input of [valueBar, editor]) {
        input.addEventListener('beforeinput', () => {
            if (input === valueBar && !edit && !valueBar.readOnly) beginEdit(valueBar);
            if (edit?.input === input) edit.atStart = input.selectionStart === 0;
        });
        input.addEventListener('input', event => {
            if (input === valueBar && !edit && !valueBar.readOnly && beginEdit(valueBar, valueBar.value)) {
                edit.atStart = true;
            }
            if (edit?.input !== input) return;
            const inputType = event.inputType ?? '';
            const value = input.value;
            if (!value.startsWith('=')) edit.formula = false;
            else if (inputType.startsWith('history') && value === edit.original.value) {
                edit.formula = edit.original.formula;
            } else if (!edit.value.startsWith('=') || (edit.atStart && inputType.startsWith('insert'))) {
                edit.formula = !/^(?:insertFromPaste|insertFromDrop|delete)/.test(inputType);
            }
            edit.value = value;
            edit.atStart = false;
            if (input === editor) valueBar.value = editor.value;
            element('cell-state').textContent = edit.formula ? 'Formula' : '';
            setNotice();
            updateControls();
            session.changed();
        });
        input.addEventListener('blur', () => {
            if (edit?.input === input) finishEdit();
        });
        input.addEventListener('keydown', event => {
            if (edit?.input !== input || event.isComposing || !['Escape', 'Enter', 'Tab'].includes(event.key)) return;
            event.preventDefault();
            const cancel = event.key === 'Escape';
            if (!finishEdit(cancel)) return;
            leaveGrid = cancel;
            if (!cancel) navigate(event.key, event.shiftKey);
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
            select({
                row: wholeSheet ? axisStep(rowOffsets, last ? rowCount : -1, last ? -1 : 1) ?? from.row : from.row,
                column: axisStep(columnOffsets, last ? columnCount : -1, last ? -1 : 1) ?? from.column
            }, extend);
            return;
        }
        if (key === 'PageDown' || key === 'PageUp') {
            const step = key === 'PageDown' ? 1 : -1;
            const distance = Math.max(headingHeight, grid.clientHeight - headingHeight);
            const row = indexAt(rowOffsets, topOf(from.row) + step * distance);
            select({ ...from, row: heightOf(row) ? row : axisStep(rowOffsets, row, step) ?? from.row }, extend);
            return;
        }
        const [rowDelta, columnDelta] = key === 'Enter' ? [shift ? -1 : 1, 0] : arrows[key];
        const merge = mergeAt(from);
        const row = merge && rowDelta ? (rowDelta > 0 ? merge.bottom : merge.anchor.row) : from.row;
        const column = merge && columnDelta ? (columnDelta > 0 ? merge.right : merge.anchor.column) : from.column;
        select({
            row: axisStep(rowOffsets, row, rowDelta) ?? from.row,
            column: axisStep(columnOffsets, column, columnDelta) ?? from.column
        }, extend);
    }

    function axisStep(offsets, start, step) {
        if (!step) return start;
        for (let index = start + step; index >= 0 && index < offsets.length - 1; index += step) {
            if (offsets[index + 1] > offsets[index]) return index;
        }
        return null;
    }

    function applyRange(top, left, matrix, copied) {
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
        if (!record(pasteChanges(top, left, matrix, width, copied, result))) return;
        // Even an entirely covered paste must retire the previous Delete range.
        active = cellVisible(first) ? first : result.firstWritable ?? first;
        end = { ...last, pasteOrigin: first };
        showSelection(active);
        reportSkipped(result.skipped);
    }

    function reportSkipped(skipped) {
        setNotice(skipped ? 'Skipped ' + skipped + (skipped === 1 ? ' read-only cell.' : ' read-only cells.') : '');
    }

    function* pasteChanges(top, left, matrix, width, copied, result) {
        for (const [rowOffset, row] of matrix.entries()) {
            for (const [columnOffset, text] of row.entries()) {
                const position = { row: top + rowOffset, column: left + columnOffset };
                const cellAddress = address(position);
                if (!positionVisible(position)) {
                    setNotice('Paste needs a visible destination range. Check ' + cellAddress + '. Nothing was pasted.');
                    yield null;
                    return;
                }
                if (!cellVisible(position) || readOnlyCell(currentSheet, cellAddress)) {
                    result.skipped++;
                    continue;
                }
                result.firstWritable ??= position;
                const formula = copied?.formulas.has(rowOffset * width + columnOffset) ?? false;
                const value = formula ? shiftedFormula(text, top - copied.top, left - copied.left) : text;
                if (value === null) {
                    setNotice('Cannot paste a formula into ' + cellAddress +
                        '. Check the formula syntax and keep references within ' + gridRange + '.');
                    yield null;
                    return;
                }
                yield { address: cellAddress, entry: { value, formula } };
            }
        }
    }

    function isNumber(value) {
        return numberPattern.test(value) && Number.isFinite(Number(value));
    }

    function isEditedNumber(value) {
        if (value.length > 32 || !isNumber(value)) return false;
        const digits = value.split(/[eE]/, 1)[0].replace(/[+.-]/g, '').replace(/^0+/, '');
        const magnitude = Math.abs(Number(value));
        return digits.length <= 15 && magnitude <= 9.99999999999999e307 &&
            (!digits.length || magnitude >= 2.2250738585072014e-308);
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
        if (readOnlySheet(currentSheet) || !finishEdit()) return;
        setNotice();
        if (record(fillChanges(down))) grid.focus({ preventScroll: true });
    }

    function* fillChanges(down) {
        const { top, bottom, left, right } = bounds();
        for (let row = top; row <= bottom; row++) {
            for (let column = left; column <= right; column++) {
                const target = address({ row, column });
                if (readOnlyCell(currentSheet, target)) {
                    setNotice('The selection includes read-only cell ' + target + '. Nothing was filled.');
                    yield null;
                    return;
                }
                if (down ? row === top : column === left) continue;
                const source = down ? { row: top, column } : { row, column: left };
                const entry = entryAt(currentSheet, address(source));
                const value = entry.formula ? shiftedFormula(entry.value, row - source.row, column - source.column) : entry.value;
                if (value === null) {
                    setNotice('Cannot fill ' + target +
                        '. Check the formula syntax and keep references within ' + gridRange + '. Nothing was filled.');
                    yield null;
                    return;
                }
                yield { address: target, entry: { value, formula: entry.formula } };
            }
        }
    }

    function autoSum() {
        if (readOnlySheet(currentSheet) || !finishEdit()) return;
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

    function sortSelection(direction) {
        if (readOnlySheet(currentSheet) || !finishEdit()) return;
        const { top, bottom, left, right } = bounds();
        if (top === bottom) return;
        const keys = [];
        const drafts = pending.get(currentSheet.name);
        for (let row = top; row <= bottom; row++) {
            for (let column = left; column <= right; column++) {
                const cellAddress = address({ row, column });
                const formula = drafts?.get(cellAddress)?.formula ?? (currentSheet.cells.get(cellAddress)?.formula != null);
                if (readOnlyCell(currentSheet, cellAddress) || formula) {
                    setNotice('The selection cannot be sorted because ' + cellAddress + ' is read-only or contains a formula.');
                    return;
                }
            }
            const value = entryAt(currentSheet, address({ row, column: active.column })).value;
            keys.push({ row, key: isNumber(value) ? Number(value) : value });
        }
        keys.sort(({ key: a }, { key: b }) => {
            if (a === '' || b === '') return Number(a === '') - Number(b === '');
            if (typeof a === 'number' && typeof b === 'number') return direction * (a - b);
            if (typeof a !== typeof b) return direction * (typeof a === 'number' ? -1 : 1);
            return direction * textOrder.compare(a, b);
        });
        setNotice();
        if (record(sortChanges(keys, top, left, right))) grid.focus({ preventScroll: true });
    }

    function* sortChanges(keys, top, left, right) {
        for (const [offset, { row }] of keys.entries()) {
            if (row === top + offset) continue;
            for (let column = left; column <= right; column++) {
                const { value, formula } = entryAt(currentSheet, address({ row, column }));
                yield { address: address({ row: top + offset, column }), entry: { value, formula } };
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
            const display = cellDisplay(currentSheet, key);
            if (pattern.test(entryAt(currentSheet, key).value) || pattern.test(display.raw) ||
                pattern.test(formattedValue(display, currentSheet.date1904))) {
                const position = parseAddress(key);
                if (position && cellVisible(position)) found.push(positionIndex(position));
            }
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
        if (!currentSheet || readOnlySheet(currentSheet) || !finishEdit() || !matches.size) return;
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
            const next = { value, formula: false };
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

    grid.addEventListener('keydown', event => {
        if (event.target !== grid || event.isComposing || !currentSheet) return;
        finishDrag();
        const { key, shiftKey } = event;
        const shortcut = (event.ctrlKey || event.metaKey) && !event.getModifierState('AltGraph');
        if (shortcut) {
            if (key.toLowerCase() === 'z' || key.toLowerCase() === 'y') {
                event.preventDefault();
                applyHistory(key.toLowerCase() === 'z' && !shiftKey);
            } else if (key.toLowerCase() === 'b' || key.toLowerCase() === 'i') {
                event.preventDefault();
                if (key.toLowerCase() === 'b') toggleFormat('bold', boldButton);
                else toggleFormat('italic', italicButton);
            } else if (key === 'Home' || key === 'End') {
                event.preventDefault();
                if (finishEdit()) navigate(key, shiftKey, true);
            } else if (key.toLowerCase() === 'g') {
                event.preventDefault();
                nameBox.focus();
            }
            return;
        }
        if (event.altKey && !event.getModifierState('AltGraph')) {
            if (key === 'ArrowDown' && !cellChoices.hidden) {
                event.preventDefault();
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
        if (key === 'Tab' && (leaveGrid || (!hasVisibleSelection() && !nearestVisiblePosition(active)))) {
            leaveGrid = false;
            return;
        }
        leaveGrid = key === 'Escape';
        if (key === 'Escape') {
            event.preventDefault();
            finishEdit(true);
            select(active);
        } else if (Object.hasOwn(arrows, key) || ['Enter', 'Tab', 'Home', 'End', 'PageUp', 'PageDown'].includes(key)) {
            event.preventDefault();
            if (finishEdit()) navigate(key, shiftKey);
        } else if (key === 'Delete' || key === 'Backspace') {
            event.preventDefault();
            if (!readOnlySheet(currentSheet) && finishEdit()) {
                const result = { skipped: 0 };
                if (record(clearChanges(result))) reportSkipped(result.skipped);
            }
        } else if (key === 'F2' || [...key].length === 1) {
            event.preventDefault();
            if (finishEdit()) beginEdit(editor, key === 'F2' ? undefined : key);
        }
    });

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

    function parseTsv(text) {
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
            if (index >= text.length) return result;
            result.push([]);
        }
    }

    grid.addEventListener('copy', event => {
        if (event.target !== grid || !currentSheet || !event.clipboardData) return;
        const { top, bottom, left, right } = bounds();
        const matrix = [];
        const formulas = new Set();
        const width = right - left + 1;
        for (let row = top; row <= bottom; row++) {
            const line = [];
            for (let column = left; column <= right; column++) {
                const entry = entryAt(currentSheet, address({ row, column }));
                if (entry.formula) formulas.add((row - top) * width + column - left);
                line.push(quoteTsv(entry.value));
            }
            matrix.push(line.join('\t'));
        }
        const text = matrix.join('\r\n');
        event.clipboardData.setData('text/plain', text);
        copiedRange = undefined;
        if (formulas.size) {
            const token = crypto.getRandomValues(new Uint32Array(4)).join('-');
            event.clipboardData.setData(workbookClipboardType, token);
            copiedRange = { token, text, top, left, formulas };
        }
        event.preventDefault();
    });

    grid.addEventListener('paste', event => {
        if (event.target !== grid || readOnlySheet(currentSheet) || !event.clipboardData) return;
        if (!event.clipboardData.types.includes('text/plain')) return;
        event.preventDefault();
        const text = event.clipboardData.getData('text/plain');
        const matrix = parseTsv(text);
        if (!matrix) {
            setNotice('The pasted range must fit within ' + gridRange + '.');
            return;
        }
        const { top, left } = bounds();
        const sameCopy = copiedRange && event.clipboardData.getData(workbookClipboardType) === copiedRange.token &&
            (text === copiedRange.text || text.replaceAll('\r\n', '\n') === copiedRange.text.replaceAll('\r\n', '\n'));
        applyRange(top, left, matrix, sameCopy ? copiedRange : undefined);
    });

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

    function indexValidations(layout) {
        const rules = layout?.validations ?? [];
        if (!Array.isArray(rules) || rules.length > 64 ||
            rules.some(rule => !rule || !Array.isArray(rule.ranges) || !rule.ranges.length ||
                rule.ranges.some(range => !range || !validGridRange(range)) ||
                typeof rule.allowBlank !== 'boolean' ||
                [rule.prompt, rule.error].some(text => text != null && typeof text !== 'string') ||
                (rule.choices != null ? !Array.isArray(rule.choices) || !rule.choices.length || rule.choices.length > 256 ||
                    rule.choices.some(choice => typeof choice !== 'string' || !choice.length || choice.length > 256)
                    : !Number.isSafeInteger(rule.minimum) || !Number.isSafeInteger(rule.maximum) || rule.minimum > rule.maximum)) ||
            rules.reduce((count, rule) => count + rule.ranges.length, 0) > 128 ||
            (rules.length > 0 && layout?.validatedInputsOnly !== true)) {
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
        let remainingBarCells = 4096;
        let remainingScaleCells = 4096;
        for (const rule of ordered) {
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
        }
        return rules.length ? { rules, rangeRules } : undefined;
    }

    function indexRanges(ranges, description) {
        if (!Array.isArray(ranges) || ranges.some(range => !range || !validGridRange(range)))
            throw new Error('The server returned invalid ' + description + ' ranges.');
        return ranges.map(({ startRow, startColumn, endRow, endColumn }) => ({
            top: startRow - 1, left: startColumn - 1, bottom: endRow - 1, right: endColumn - 1
        }));
    }

    function isFormatId(id) {
        return Number.isInteger(id) && id >= 0 && id <= 0xffffffff;
    }

    function indexFormat(format) {
        if (format == null) return defaultFormat;
        const { bold, italic, color, fill, fillId, fillFingerprint, numberFormat, numberFormatId } = format;
        const validFillReference = fill === 'unsupported'
            ? isFormatId(fillId) && typeof fillFingerprint === 'string' && fillFingerprintPattern.test(fillFingerprint)
            : fillId == null && fillFingerprint == null;
        if (typeof format !== 'object' || Array.isArray(format) ||
            (bold != null && typeof bold !== 'boolean') || (italic != null && typeof italic !== 'boolean') ||
            (color != null && (typeof color !== 'string' || !hexColor.test(color))) ||
            (fill != null && fill !== 'none' && fill !== 'unsupported' && (typeof fill !== 'string' || !hexColor.test(fill))) ||
            !validFillReference ||
            (numberFormat != null && !['general', 'number', 'percent', 'currency', 'date', 'custom'].includes(numberFormat)) ||
            (numberFormatId != null && (!isFormatId(numberFormatId) || numberFormat == null ||
                numberFormat === 'general' || numberFormat === 'custom'))) {
            throw new Error('The server returned invalid cell formatting.');
        }
        return {
            bold: bold ?? defaultFormat.bold,
            explicitNotBold: bold === false,
            italic: italic ?? defaultFormat.italic,
            color: color?.toUpperCase() ?? defaultFormat.color,
            hasColor: color != null,
            fill: hexColor.test(fill) ? fill.toUpperCase() : fill ?? defaultFormat.fill,
            fillId: fillId ?? undefined,
            fillFingerprint: fillFingerprint ?? undefined,
            numberFormat: numberFormat ?? defaultFormat.numberFormat,
            numberFormatId: numberFormatId ?? undefined
        };
    }

    function indexAxisFormats(formats, count) {
        const index = new Map();
        if (formats == null) return index;
        if (typeof formats !== 'object' || Array.isArray(formats)) {
            throw new Error('The server returned invalid row or column formatting.');
        }
        for (const [key, format] of Object.entries(formats)) {
            const position = Number(key);
            if (!/^[1-9]\d*$/.test(key) || position > count || format == null) {
                throw new Error('The server returned invalid row or column formatting.');
            }
            index.set(position - 1, indexFormat(format));
        }
        return index;
    }

    function indexWorkbook(data) {
        const sheetNames = new Set();
        let hasPreviewTargets = false;
        const indexed = {
            ...data,
            sheets: data.sheets.map(worksheet => {
                if (!worksheet.name || sheetNames.has(worksheet.name) || typeof worksheet.readOnly !== 'boolean' ||
                    (worksheet.date1904 != null && typeof worksheet.date1904 !== 'boolean')) {
                    throw new Error('The server returned an invalid worksheet.');
                }
                sheetNames.add(worksheet.name);
                hasPreviewTargets ||= Boolean(worksheet.charts?.length);
                const formatTable = worksheet.cellFormats === undefined ? [] : worksheet.cellFormats;
                if (!Array.isArray(formatTable)) throw new Error('The server returned invalid cell formatting.');
                const formats = formatTable.map(format => {
                    if (format == null) throw new Error('The server returned invalid cell formatting.');
                    return indexFormat(format);
                });
                const cells = new Map();
                const resultAddresses = [];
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
                    cells.set(cell.address, { ...cell, format });
                    if (hasFormulaOutput(cell)) resultAddresses.push(cell.address);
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
                return {
                    name: worksheet.name,
                    readOnly: worksheet.readOnly,
                    date1904: worksheet.date1904 === true,
                    readOnlyRows: indexRanges(worksheet.readOnlyRanges, 'read-only cell'),
                    tableInputRows: indexRanges(worksheet.layout?.tableInputs ?? [], 'table input'),
                    rowFormats: indexAxisFormats(worksheet.rowFormats, rowCount),
                    columnFormats: indexAxisFormats(worksheet.columnFormats, columnCount),
                    defaultFormat: indexFormat(worksheet.layout?.defaultFormat),
                    layout: worksheet.layout,
                    styledTables: indexTableStyles(worksheet.layout),
                    validations: indexValidations(worksheet.layout),
                    conditionalFormats: indexConditionalFormats(worksheet.layout),
                    charts: worksheet.charts,
                    merges,
                    internalLinks: new Map(),
                    resultAddresses,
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
                const source = linkPosition(worksheet, link.address);
                const target = linkPosition(targetSheet, link.targetAddress);
                const sourceMerge = source && mergeAt(source, worksheet);
                if (source && target && (!sourceMerge || address(sourceMerge.anchor) === link.address) &&
                    !worksheet.internalLinks.has(link.address))
                    worksheet.internalLinks.set(link.address, { targetSheet: targetSheet.name, target });
            }
        }
        return { ...indexed, hasPreviewTargets };
    }

    function linkPosition(worksheet, cellAddress) {
        const position = typeof cellAddress === 'string' ? parseAddress(cellAddress) : null;
        if (!position || address(position) !== cellAddress) return null;
        const layout = worksheet.layout;
        if ((layout?.rowHeights?.[position.row + 1] ?? layout?.defaultRowHeight) === 0 ||
            (layout?.columnWidths?.[position.column + 1] ?? layout?.defaultColumnWidth) === 0) return null;
        return position;
    }

    function showWorkbook(data) {
        const name = currentSheet?.name;
        workbook = data;
        resetPendingCalculation();
        currentSheet = data.sheets.find(worksheet => worksheet.name === name) ?? data.sheets[0];
        const heading = element('workbook-name');
        heading.textContent = data.name;
        heading.title = data.name;
        document.title = data.name + ' · CellBridge';
        refreshSheet();
    }

    function readWorkbook(signal) {
        return client.read(signal).then(indexWorkbook);
    }

    function busyForPeerRefresh() {
        const focused = document.activeElement;
        return Boolean(edit || structureDialog.open || submittedChanges || conflictRequiresReload || session.recoveryMessage ||
            dragging || extending || focused === nameBox || findBar.contains(focused) ||
            colorTools.some(tool => tool.input === focused));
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
                    install: installPeerWorkbook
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

    function prepareMerge(fresh) {
        if (!fresh?.canEdit || fresh.mergeScope !== workbook.mergeScope || !fresh.version.trim() ||
            fresh.version === workbook.version || !fresh.csrfToken.trim() ||
            fresh.sheets.length !== workbook.sheets.length ||
            fresh.sheets.some((worksheet, index) => worksheet.name !== workbook.sheets[index].name)) return false;

        const originals = new Map(workbook.sheets.map(worksheet => [worksheet.name, worksheet]));
        const refreshed = new Map(fresh.sheets.map(worksheet => [worksheet.name, worksheet]));
        const targetMatches = (name, cellAddress) => mergeTargetMatches(originals.get(name), refreshed.get(name), cellAddress);
        // Edits made during the request will be carried forward to the fresh view, including an open draft.
        for (const changedSheets of [submittedChanges, pending]) {
            for (const [name, cells] of changedSheets) {
                if ([...cells.keys()].some(cellAddress => !targetMatches(name, cellAddress))) return false;
            }
        }
        if (edit && !targetMatches(currentSheet.name, edit.address)) return false;
        if (!fitsSaveRequest(pending, fresh)) return false;

        // Keep only transactions that can still be applied in order without restoring an older server value.
        for (const history of [undo, redo]) {
            const lastUnsafe = history.findLastIndex(transaction =>
                transaction.changes.some(change => !targetMatches(transaction.sheet, change.address)));
            if (lastUnsafe >= 0) history.splice(0, lastUnsafe + 1);
        }
        return true;
    }

    function postChanges(attempt, base, changes) {
        if (!fitsSaveRequest(changes, base)) throw new Error(requestLimitMessage);
        return attempt.post(async () => indexWorkbook(await client.save(base.version, cellChanges(changes, base), base.csrfToken)));
    }

    async function saveWithReconciliation(attempt) {
        try {
            return await postChanges(attempt, workbook, submittedChanges);
        } catch (error) {
            if (error.status !== 409) throw error;
            if (structureDialog.open) structureStale = true;
            attempt.checkSavePermission();
            if (typeof workbook.mergeScope !== 'string' || !workbook.mergeScope.trim()) throw error;

            const fresh = await readWorkbook().catch(() => null);
            attempt.checkSavePermission();
            if (!prepareMerge(fresh)) {
                conflictRequiresReload = true;
                throw error;
            }
            // Edits made during the retry must start from the server values we just checked.
            showWorkbook(fresh);
            // The first batch was rejected. Take a new snapshot so the retry includes newer edits and undos.
            submittedChanges = pending;
        }

        if (!submittedChanges.size) return workbook;
        try {
            return await postChanges(attempt, workbook, submittedChanges);
        } catch (error) {
            if (error.status === 409) conflictRequiresReload = true;
            throw error;
        }
    }

    async function save(automatic, attempt) {
        if (submittedChanges || postingStructure || conflictRequiresReload || !workbook?.canEdit ||
            (automatic && (edit || saveError || structureDialog.open))) return false;
        if (!finishEdit()) return false;
        if (!pending.size) return;
        submittedChanges = pending;
        // Keep a finished preview visible until the save returns. Replacing the
        // workbook or making another edit invalidates it.
        if (pendingCalculation && !pendingCalculation.sheets) resetPendingCalculation();
        saveError = '';
        setNotice();
        updateControls();
        try {
            const original = workbook;
            const data = await saveWithReconciliation(attempt);
            const reconciled = workbook !== original;
            pending = changesAfterSave(pending, data);
            acknowledgeNumberFormats(data);
            lastSaveAutomatic = automatic;
            if (data !== workbook) showWorkbook(data);
            // End a manual flush without committing a draft that the user started during recovery.
            if (reconciled && editChanged()) return false;
        } catch (error) {
            if (!session.isSaveUnavailable(error) && !session.recoveryMessage) {
                saveError = error.message + (error.status === 409 ? ' Copy your changes before reloading.' : ' Your changes are still here.');
            }
            return false;
        } finally {
            submittedChanges = undefined;
            const previousCalculation = pendingCalculation;
            if (previousCalculation && (!previousCalculation.sheets || conflictRequiresReload) && resetPendingCalculation()) {
                const addresses = new Set();
                addInvalidatedResults(addresses, previousCalculation);
                renderPendingResults(addresses);
            }
            updateValueBar();
            updateControls();
            updateNotice();
        }
    }

    function canAuthorStructure() {
        return workbook?.canWrite === true && !readOnlySheet(currentSheet) &&
            !conflictRequiresReload && !session.recoveryMessage;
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

    function configureStructure() {
        const kind = structureCommand.value;
        const { first, last, tableRange } = structureTarget;
        const singleTableCell = tableRange && address(first) === address(last);
        for (const fields of structureFields) {
            fields.hidden = !fields.dataset.commands.split(' ').includes(kind);
            fields.disabled = applyingStructure || fields.hidden;
        }
        const comparison = element('structure-comparison');
        comparison.hidden = comparison.disabled = element('structure-rule-type').value !== 'comparison';
        const descriptions = {
            insertRow: 'Insert one row above row ' + (first.row + 1) + '.',
            deleteRow: 'Delete row ' + (first.row + 1) + ' and shift the rows below it up.',
            insertColumn: 'Insert one column before column ' + columnName(first.column) + '.',
            deleteColumn: 'Delete column ' + columnName(first.column) + ' and shift the columns after it one position to the left.',
            rowHeight: 'Enter 0 to hide the selected rows.',
            columnWidth: 'Enter 0 to hide the selected columns.',
            merge: 'Clear the other cells first. The upper-left cell keeps its value.',
            split: 'Separate merged cells in the selection.',
            border: 'Apply a thin border to cells in the selection.',
            createTable: 'Use the first row of the selection as the table headers.',
            resizeTable: tableRange
                ? 'Keep ' + address(tableRange.first) + ' as the first cell of the table.'
                : 'Start the selection inside a table that can be resized.',
            styleTable: 'Apply a style to the table at the start of the selection.',
            renameTableHeader: 'Select one table header cell and enter its new name.',
            toggleTableTotals: 'Select one table cell. Showing totals adds a sum for its column in the blank row below the table.',
            setTableColumnFormula: 'Select a table data cell. Use arithmetic and columns in the same row, such as =[@Price]*[@Quantity].',
            deleteTable: 'Convert the table at the start of the selection to ordinary cells and keep its values.',
            addChart: element('structure-chart-type').value === 'pie'
                ? 'Use a header row, then one category column and one value column.'
                : 'Use a header row and a category column, followed by up to six value columns.',
            deleteChart: 'Enter the unique title of a chart on this worksheet.',
            addRule: 'Apply a conditional formatting rule to the selection.',
            clearRules: 'Select the full range of each rule you want to clear.'
        };
        structureHelp.textContent = descriptions[kind];
        structureApply.textContent = structureCommand.selectedOptions[0].textContent;
        structureApply.disabled = applyingStructure || structureStale || !canAuthorStructure() ||
            (!hasVisibleSelection() && kind !== 'rowHeight' && kind !== 'columnWidth') ||
            (kind === 'resizeTable' && !tableRange) ||
            (kind === 'renameTableHeader' && (!singleTableCell || first.row !== tableRange.first.row)) ||
            (kind === 'toggleTableTotals' && !singleTableCell) ||
            (kind === 'setTableColumnFormula' && (!singleTableCell || first.row === tableRange.first.row));
    }

    function prepareStructureFields() {
        const { first, last, tableRange } = structureTarget;
        const kind = structureCommand.value;
        if (kind === 'rowHeight' || kind === 'columnWidth') {
            const isRow = kind === 'rowHeight';
            const layout = currentSheet.layout;
            const size = element('structure-size');
            element('structure-size-label').textContent = isRow ? 'Height in points' : 'Width in Excel characters';
            size.max = isRow ? '409' : '255';
            size.value = isRow
                ? layout?.rowHeights?.[first.row + 1] ?? layout?.defaultRowHeight ?? 15
                : layout?.columnWidths?.[first.column + 1] ?? layout?.defaultColumnWidth ?? 8.43;
        } else if (kind === 'resizeTable' && tableRange) {
            const resizeEnd = address(first) === address(tableRange.first) && address(first) !== address(last)
                ? last : tableRange.last;
            element('structure-table-range').value = rangeAddress(tableRange.first, resizeEnd);
        } else if (kind === 'renameTableHeader') {
            element('structure-table-header').value = currentSheet.cells.get(address(first))?.value ?? '';
        } else if (kind === 'setTableColumnFormula') {
            element('structure-column-formula').value = currentSheet.cells.get(address(first))?.formula ?? '';
        }
        configureStructure();
    }

    function openStructure() {
        if (!canAuthorStructure() || applyingStructure || submittedChanges || structureDialog.open || !finishEdit()) return;
        const { top, bottom, left, right } = bounds();
        const first = { row: top, column: left };
        const last = { row: bottom, column: right };
        const table = currentSheet.layout?.tables?.map(table => table.range).find(range => validGridRange(range) &&
            range.startRow <= top + 1 && range.endRow >= top + 1 &&
            range.startColumn <= left + 1 && range.endColumn >= left + 1);
        const tableRange = table && {
            first: { row: table.startRow - 1, column: table.startColumn - 1 },
            last: { row: table.endRow - 1, column: table.endColumn - 1 }
        };
        structureTarget = { sheet: currentSheet.name, first, last, tableRange };
        structureStale = false;
        structureForm.reset();
        element('structure-selection').textContent = currentSheet.name + ' · ' + rangeAddress(first, last);
        const titles = new Set((currentSheet.charts ?? []).map(chart => chart.title?.trim()).filter(Boolean));
        element('structure-chart-titles').replaceChildren(...Array.from(titles, title => new Option(title, title)));
        showStructureMessage('');
        prepareStructureFields();
        structureDialog.showModal();
    }

    function structureEdit() {
        const { sheet, first, last, tableRange } = structureTarget;
        const formData = new FormData(structureForm);
        const kind = structureCommand.value;
        let range = rangeAddress(first, last);
        if (kind === 'resizeTable') {
            const positions = formData.get('range').split(':').map(parseAddress);
            const [start, end] = positions;
            if (positions.length !== 2 || !start || !end || !tableRange ||
                address(start) !== address(tableRange.first) || end.row < start.row || end.column < start.column) {
                throw new Error('Enter a range that starts at ' + address(tableRange.first) + ', with the last cell at or below and to the right of it.');
            }
            range = rangeAddress(start, end);
        }

        const command = { kind, sheet, range };
        for (const field of ['name', 'type', 'operator', 'color', 'size', 'value']) {
            const value = formData.get(field)?.trim();
            if (!value) continue;
            command[field] = field === 'size' || field === 'value' ? Number(value)
                : field === 'color' ? value.toUpperCase() : value;
        }
        if (kind === 'deleteChart' && !command.name) throw new Error('Enter the chart title.');
        if (kind === 'merge' && first.row === last.row && first.column === last.column) {
            throw new Error('Select at least two cells to merge.');
        }
        if (kind === 'addChart') {
            const dataRows = last.row - first.row;
            const values = last.column - first.column;
            if (dataRows < 1 || dataRows > 128 || values < 1 || values > (command.type === 'pie' ? 1 : 6)) {
                throw new Error('Select a header row, 1 to 128 data rows, a category column, and ' +
                    (command.type === 'pie' ? 'one value column.' : 'one to six value columns.'));
            }
        }
        if (kind === 'createTable') command.header = true;
        return command;
    }

    async function applyStructure(event) {
        event.preventDefault();
        if (!structureDialog.open || applyingStructure || structureApply.disabled || !canAuthorStructure()) return;
        let command;
        try {
            command = structureEdit();
        } catch (error) {
            showStructureMessage(error.message);
            return;
        }

        applyingStructure = true;
        structureCommand.disabled = structureCancel.disabled = true;
        showStructureMessage('Saving workbook…', true);
        configureStructure();
        updateControls();
        try {
            const flushed = await session.flush({ explicit: true });
            if (structureStale && !conflictRequiresReload && !session.recoveryMessage) {
                showStructureMessage('The workbook changed while your cell edits were saving. Close this dialog and review the selection before trying again.');
                return;
            }
            if (!flushed || pending.size || !canAuthorStructure() || currentSheet.name !== command.sheet) {
                showStructureMessage(session.recoveryMessage || saveError || 'Save your cell edits before applying this command.');
                return;
            }

            postingStructure = true;
            session.changed();
            updateControls();
            const { version, csrfToken } = workbook;
            const data = await session.post(async () => indexWorkbook(await client.saveEdit(version, command, csrfToken)));
            lastSaveAutomatic = false;
            saveError = '';
            undo.length = redo.length = 0;
            copiedRange = undefined;
            setNotice();
            showWorkbook(data);
            structureDialog.close();
        } catch (error) {
            if (error.status === 409) {
                conflictRequiresReload = true;
                setNotice('A newer workbook version is available. Reopen the workbook before applying this command.');
            }
            showStructureMessage(session.recoveryMessage || notice || error.message);
        } finally {
            applyingStructure = postingStructure = false;
            structureCommand.disabled = structureCancel.disabled = false;
            if (structureDialog.open) configureStructure();
            session.changed();
            updateControls();
            updateNotice();
        }
    }

    structureButton.addEventListener('click', openStructure);
    structureForm.addEventListener('submit', applyStructure);
    structureCommand.addEventListener('change', () => {
        showStructureMessage('');
        prepareStructureFields();
    });
    for (const id of ['structure-chart-type', 'structure-rule-type']) {
        element(id).addEventListener('change', configureStructure);
    }
    structureCancel.addEventListener('click', () => structureDialog.close());
    structureDialog.addEventListener('cancel', event => {
        if (applyingStructure) event.preventDefault();
    });
    structureDialog.addEventListener('close', () => {
        session.changed();
        grid.focus({ preventScroll: true });
    });

    saveButton.addEventListener('click', () => session.flush({ explicit: true }));
    undoButton.addEventListener('click', () => applyHistory(true));
    redoButton.addEventListener('click', () => applyHistory(false));
    boldButton.addEventListener('click', () => toggleFormat('bold', boldButton));
    italicButton.addEventListener('click', () => toggleFormat('italic', italicButton));
    noFillButton.addEventListener('click', () => applyFormat('fill', 'none'));
    for (const { property, input, button } of colorTools) {
        const applyColor = () => {
            const value = input.value.toUpperCase();
            if (!input.disabled && hexColor.test(value)) applyFormat(property, value);
            updateFormatControls();
        };
        input.addEventListener('change', applyColor);
        button.addEventListener('click', applyColor);
    }
    numberFormat.addEventListener('change', () => {
        if (!numberFormat.disabled && (numberFormat.value === 'general' || numberFormat.value === 'date' ||
            Object.hasOwn(numberFormats, numberFormat.value))) {
            applyFormat('numberFormat', numberFormat.value);
        }
        updateFormatControls();
    });
    autoSumButton.addEventListener('click', autoSum);
    fillDown.addEventListener('click', () => fillSelection(true));
    fillRight.addEventListener('click', () => fillSelection(false));
    sortAscending.addEventListener('click', () => sortSelection(1));
    sortDescending.addEventListener('click', () => sortSelection(-1));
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
        if (structureDialog.open && ['s', 'f', 'h'].includes(key)) {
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
