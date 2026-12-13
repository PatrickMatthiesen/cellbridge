'use strict';

(() => {
    const rowCount = 500;
    const columnCount = 52;
    const columnsPerWord = 32;
    const wordsPerRow = Math.ceil(columnCount / columnsPerWord);
    const changeLimit = 1000;
    const requestLimit = 256 * 1024;
    const cellLengthLimit = 32767;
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
    const saveButton = element('save');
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
    let rowHeight = baseRow;
    let columnWidth = baseColumn;
    let zoom = 100;
    const headerWidth = parseFloat(style.getPropertyValue('--row-header'));
    const { documentId, apiUrl } = document.body.dataset;
    let client;

    let workbook;
    let currentSheet;
    let active = { row: 0, column: 0 };
    let end = active;
    let edit;
    let windowKey;
    let frame;
    let dragging = false;
    let extending = false;
    const matches = new Map();
    let leaveGrid = false;
    let submittedChanges;
    let lastSaveAutomatic = false;
    let saveError = '';
    let conflictRequiresReload = false;
    let notice = '';
    let loadFailed = false;
    let pending = new Map();
    const undo = [];
    const redo = [];
    const session = window.CellBridgeSession({ dirty, save });
    const numberPattern = /^[+-]?(?:(?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
    const textOrder = new Intl.Collator(undefined, { sensitivity: 'base' });
    const defaultFormat = { bold: false, italic: false, color: '#000000', fill: 'none', numberFormat: 'general' };
    const formatProperties = Object.keys(defaultFormat);
    const formatReferences = { fill: ['fillId', 'fillFingerprint'], numberFormat: ['numberFormatId'] };
    const hexColor = /^#[0-9a-f]{6}$/i;
    const fillFingerprintPattern = /^[0-9a-f]{64}$/;
    const decimalPlaces = { minimumFractionDigits: 2, maximumFractionDigits: 2 };
    const numberFormats = {
        number: new Intl.NumberFormat('en-US', { ...decimalPlaces, useGrouping: false }),
        percent: new Intl.NumberFormat('en-US', { ...decimalPlaces, style: 'percent', useGrouping: false }),
        currency: new Intl.NumberFormat('en-US', { ...decimalPlaces, style: 'currency', currency: 'USD' })
    };
    const dateEpoch = Date.UTC(1899, 11, 31);
    const dateEpoch1904 = Date.UTC(1904, 0, 1);
    const millisecondsPerDay = 86400000;
    const customFormatHelp = 'Custom number formats are preserved. Use Excel to change them.';

    const columnName = column => column < 26
        ? String.fromCharCode(65 + column)
        : 'A' + String.fromCharCode(65 + column - 26);
    const columnNames = Array.from({ length: columnCount }, (_, column) => columnName(column));
    const address = ({ row, column }) => columnNames[column] + (row + 1);
    function parseAddress(text) {
        const parts = /^\$?([A-Z]{1,2})\$?([1-9]\d{0,2})$/.exec(text.trim().toUpperCase());
        if (!parts) return null;
        const row = Number(parts[2]) - 1;
        const column = columnNames.indexOf(parts[1]);
        return column >= 0 && row < rowCount ? { row, column } : null;
    }
    const leftOf = column => headerWidth + column * columnWidth;
    const topOf = row => (row + 1) * rowHeight;
    const clamp = (number, count) => Math.min(count - 1, Math.max(0, number));
    const cellId = cellAddress => 'cell-' + cellAddress;
    const bounds = () => ({
        top: Math.min(active.row, end.row),
        bottom: Math.max(active.row, end.row),
        left: Math.min(active.column, end.column),
        right: Math.max(active.column, end.column)
    });

    function sizeSheet() {
        sheet.style.width = leftOf(columnCount) + 'px';
        sheet.style.height = topOf(rowCount) + 'px';
    }
    sizeSheet();

    function setZoom(percent) {
        if (!finishEdit()) return;
        zoom = percent;
        rowHeight = Math.round(baseRow * zoom / 100);
        columnWidth = Math.round(baseColumn * zoom / 100);
        grid.style.setProperty('--row-height', rowHeight + 'px');
        grid.style.setProperty('--column-width', columnWidth + 'px');
        grid.style.setProperty('--cell-font', baseFont * zoom / 100 + 'px');
        element('zoom').textContent = zoom + '%';
        element('zoom-in').disabled = zoom >= 200;
        element('zoom-out').disabled = zoom <= 70;
        sizeSheet();
        windowKey = null;
        if (currentSheet) reveal(active);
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

    function originalFormat(workSheet, cellAddress, cell) {
        if (cell) return cell.format;
        if (!workSheet.rowFormats.size && !workSheet.columnFormats.size) return defaultFormat;
        const { row, column } = parseAddress(cellAddress);
        return workSheet.rowFormats.get(row) ?? workSheet.columnFormats.get(column) ?? defaultFormat;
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

    function hasPendingValues(workSheet) {
        for (const [cellAddress, entry] of pending.get(workSheet.name) ?? []) {
            if (!sameValue(entry, originalEntry(workSheet, cellAddress))) return true;
        }
        return false;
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

    function cellDisplay(workSheet, cellAddress, valuesChanged) {
        const cell = workSheet.cells.get(cellAddress);
        const original = originalEntry(workSheet, cellAddress);
        const entry = pending.get(workSheet.name)?.get(cellAddress) ?? original;
        const edited = !sameValue(entry, original);
        const showingResult = !edited && cell?.calculated && !valuesChanged;
        const raw = edited ? entry.value : showingResult ? cell.value : cell?.formula ?? (cell?.calculated ? '' : original.value);
        const numeric = edited ? isEditedNumber(raw)
            : showingResult ? cell.resultType === 'number' && isNumber(raw)
            : cell?.rawType === 'number' ? raw.trim() !== '' && Number.isFinite(Number(raw))
            : cell?.rawType == null && isNumber(raw);
        return { raw, numeric, format: entry.format, rawType: edited ? null : cell?.rawType };
    }

    function formattedValue({ raw, numeric, format, rawType }, date1904) {
        const { numberFormat } = format;
        if (numberFormat === 'date') {
            if (numeric) return displayDate(Number(raw), date1904, raw);
            if (rawType === 'date' && /^\d{4}-\d{2}-\d{2}(?:$|T)/.test(raw)) return raw.slice(0, 10);
        } else if (numeric && Object.hasOwn(numberFormats, numberFormat)) {
            return numberFormats[numberFormat].format(Number(raw) || 0);
        }
        return raw;
    }

    function readOnlySheet(workSheet) {
        return !workbook?.canEdit || !workSheet || workSheet.readOnly;
    }

    function readOnlyCell(workSheet, cellAddress) {
        if (readOnlySheet(workSheet)) return true;
        const cell = workSheet.cells.get(cellAddress);
        if (cell) return cell.readOnly;
        if (!workSheet.readOnlyRows) return false;
        const twoLetters = cellAddress.charCodeAt(1) >= 65;
        const column = twoLetters ? cellAddress.charCodeAt(1) - 65 + 26 : cellAddress.charCodeAt(0) - 65;
        const row = Number(cellAddress.slice(twoLetters ? 2 : 1)) - 1;
        const word = workSheet.readOnlyRows[row * wordsPerRow + Math.floor(column / columnsPerWord)];
        return Boolean(word & (1 << (column % columnsPerWord)));
    }

    function renderSelection() {
        const { top, bottom, left, right } = bounds();
        const activeId = cellId(address(active));
        selection.style.top = topOf(top) + 'px';
        selection.style.left = leftOf(left) + 'px';
        selection.style.width = (right - left + 1) * columnWidth + 'px';
        selection.style.height = (bottom - top + 1) * rowHeight + 'px';
        columnHeaders.forEach((header, column) => header.classList.toggle('selected', column >= left && column <= right));
        for (const header of rows.querySelectorAll('.row-header')) {
            const row = Number(header.dataset.row);
            header.classList.toggle('selected', row >= top && row <= bottom);
        }
        for (const cell of rows.querySelectorAll('.cell')) {
            const row = Number(cell.dataset.row);
            const column = Number(cell.dataset.column);
            const selected = row >= top && row <= bottom && column >= left && column <= right;
            cell.classList.toggle('selected', selected);
            cell.classList.toggle('active', cell.id === activeId);
            cell.classList.toggle('match', matches.has(row * columnCount + column));
            cell.setAttribute('aria-selected', selected);
        }
        if (document.getElementById(activeId)) grid.setAttribute('aria-activedescendant', activeId);
        else grid.removeAttribute('aria-activedescendant');
    }

    function renderGrid(force = false) {
        if (!currentSheet || grid.hidden) return;
        const firstRow = clamp(Math.floor(grid.scrollTop / rowHeight) - 2, rowCount);
        const lastRow = clamp(Math.ceil((grid.scrollTop + grid.clientHeight) / rowHeight) + 2, rowCount);
        const firstColumn = clamp(Math.floor(grid.scrollLeft / columnWidth) - 1, columnCount);
        const lastColumn = clamp(Math.ceil((grid.scrollLeft + grid.clientWidth) / columnWidth) + 1, columnCount);
        const key = [firstRow, lastRow, firstColumn, lastColumn].join(':');
        if (!force && key === windowKey) return;
        windowKey = key;
        const valuesChanged = hasPendingValues(currentSheet);
        const fragment = document.createDocumentFragment();
        for (let row = firstRow; row <= lastRow; row++) {
            const rowElement = gridItem('sheet-row', 'row');
            rowElement.style.top = topOf(row) + 'px';
            rowElement.setAttribute('aria-rowindex', row + 2);
            const number = gridItem('row-header', 'rowheader', row + 1);
            number.dataset.row = row;
            number.setAttribute('aria-colindex', '1');
            rowElement.append(number);
            const cells = gridItem('row-cells', 'presentation');
            cells.style.left = leftOf(firstColumn) + 'px';
            for (let column = firstColumn; column <= lastColumn; column++) {
                const cellAddress = address({ row, column });
                const display = cellDisplay(currentSheet, cellAddress, valuesChanged);
                const { numeric, format } = display;
                const cell = gridItem('cell', 'gridcell', formattedValue(display, currentSheet.date1904));
                cell.id = cellId(cellAddress);
                cell.dataset.row = row;
                cell.dataset.column = column;
                cell.setAttribute('aria-colindex', column + 2);
                if (readOnlyCell(currentSheet, cellAddress)) {
                    cell.classList.add('read-only');
                    cell.setAttribute('aria-readonly', 'true');
                }
                if (numeric) cell.classList.add('numeric');
                if (format.bold) cell.style.fontWeight = 'bold';
                if (format.italic) cell.style.fontStyle = 'italic';
                if (format.color !== defaultFormat.color) cell.style.color = format.color;
                if (hexColor.test(format.fill)) {
                    cell.classList.add('has-fill');
                    cell.style.setProperty('--cell-fill', format.fill);
                }
                cells.append(cell);
            }
            rowElement.append(cells);
            fragment.append(rowElement);
        }
        rows.replaceChildren(fragment);
        renderSelection();
    }

    function scheduleRender() {
        if (frame) return;
        frame = requestAnimationFrame(() => {
            frame = 0;
            renderGrid();
        });
    }

    function reveal({ row, column }) {
        const left = leftOf(column);
        const top = topOf(row);
        if (left < grid.scrollLeft + headerWidth) grid.scrollLeft = left - headerWidth;
        else if (left + columnWidth > grid.scrollLeft + grid.clientWidth) {
            grid.scrollLeft = left + columnWidth - grid.clientWidth;
        }
        if (top < grid.scrollTop + rowHeight) grid.scrollTop = top - rowHeight;
        else if (top + rowHeight > grid.scrollTop + grid.clientHeight) {
            grid.scrollTop = top + rowHeight - grid.clientHeight;
        }
        renderGrid();
    }

    function* selectedAddresses({ top, bottom, left, right }) {
        for (let row = top; row <= bottom; row++) {
            for (let column = left; column <= right; column++) {
                yield address({ row, column });
            }
        }
    }

    function* selectedValues(range) {
        const valuesChanged = hasPendingValues(currentSheet);
        for (const cellAddress of selectedAddresses(range)) yield cellDisplay(currentSheet, cellAddress, valuesChanged).raw;
    }

    function updateFormatControls() {
        const format = currentSheet ? entryAt(currentSheet, address(active)).format : defaultFormat;
        const selection = { ...format };
        let disabled = readOnlySheet(currentSheet);
        let custom = false;
        let hasFill = false;
        let hasNoFill = false;
        if (currentSheet) {
            for (const cellAddress of selectedAddresses(bounds())) {
                const entry = entryAt(currentSheet, cellAddress).format;
                if (!disabled && readOnlyCell(currentSheet, cellAddress)) disabled = true;
                custom ||= entry.numberFormat === 'custom';
                hasFill ||= entry.fill !== 'none';
                hasNoFill ||= entry.fill === 'none';
                for (const property of formatProperties) {
                    if (selection[property] !== entry[property]) selection[property] = 'mixed';
                }
            }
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

    function updateValueBar() {
        updateFormatControls();
        if (!currentSheet) return;
        const range = bounds();
        const { top, bottom, left, right } = range;
        const first = address({ row: top, column: left });
        const last = address({ row: bottom, column: right });
        const cellAddress = address(active);
        const entry = entryAt(currentSheet, cellAddress);
        const readOnly = readOnlyCell(currentSheet, cellAddress);
        if (document.activeElement !== nameBox) nameBox.value = first === last ? first : first + ':' + last;
        element('summary').textContent = first === last ? '' : workbookSummary(selectedValues(range));
        if (edit?.input !== valueBar) valueBar.value = edit?.input.value ?? entry.value;
        valueBar.setAttribute('aria-label', 'Formula or value for ' + cellAddress);
        valueBar.readOnly = edit?.input === editor || readOnly;
        element('cell-state').textContent = readOnly ? 'Read-only cell' : (edit?.formula ?? entry.formula) ? 'Formula' : '';
        autoSumButton.disabled = readOnlySheet(currentSheet);
        sortAscending.disabled = sortDescending.disabled = autoSumButton.disabled || top === bottom;
        fillDown.disabled = autoSumButton.disabled || top === bottom;
        fillRight.disabled = autoSumButton.disabled || left === right;
        updateFindControls();
    }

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
        return Boolean(submittedChanges) || pending.size > 0 || editChanged();
    }

    function updateControls() {
        const changed = dirty();
        const canEdit = Boolean(workbook?.canEdit);
        saveButton.disabled = !changed || !canEdit || conflictRequiresReload || Boolean(session.recoveryMessage);
        undoButton.disabled = !canEdit || (!undo.length && !editChanged());
        redoButton.disabled = !canEdit || !redo.length;
        findButton.disabled = !currentSheet;
        const [state, label] = submittedChanges ? ['saving', 'Saving…']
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
        setExtending(false);
        end = position;
        if (!extend) active = position;
        if (scroll) reveal(position);
        renderSelection();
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
        indexMatches();
        grid.setAttribute('aria-label', currentSheet ? 'Worksheet ' + currentSheet.name : 'Worksheet');
        grid.setAttribute('aria-readonly', readOnlySheet(currentSheet));
        renderTabs();
        renderGrid(true);
        updateValueBar();
    }

    function switchSheet(name) {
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

    function cellChanges(changedSheets, base, baseChanges) {
        const changes = [];
        for (const [sheetName, cells] of changedSheets) {
            const worksheet = base.sheets.find(sheet => sheet.name === sheetName);
            for (const [cellAddress, entry] of cells) {
                const original = baseChanges?.get(sheetName)?.get(cellAddress) ?? originalEntry(worksheet, cellAddress);
                const formatOnly = sameValue(entry, original);
                const format = formatDifference(original.format, entry.format);
                if (format?.numberFormat === 'custom') {
                    delete format.numberFormat;
                    delete format.numberFormatId;
                }
                const change = { sheet: sheetName, address: cellAddress, value: formatOnly ? '' : entry.value };
                if (format && Object.keys(format).length) change.format = format;
                if (formatOnly) {
                    if (!change.format) continue;
                    change.formatOnly = true;
                } else if (entry.formula) change.formula = true;
                changes.push(change);
            }
        }
        return changes;
    }

    function changesAfterSave(latest, savedWorkbook) {
        const remaining = new Map(latest);
        for (const [sheetName, submittedCells] of submittedChanges) {
            const originalSheet = workbook.sheets.find(worksheet => worksheet.name === sheetName);
            const savedSheet = savedWorkbook?.sheets.find(worksheet => worksheet.name === sheetName);
            const cells = new Map(remaining.get(sheetName));
            for (const [cellAddress, submitted] of submittedCells) {
                // A missing entry can be an undo to the state before this save.
                const desired = cells.get(cellAddress) ?? originalEntry(originalSheet, cellAddress);
                const saved = savedSheet ? originalEntry(savedSheet, cellAddress) : submitted;
                const rebased = applyEntryDifference(submitted, desired, saved);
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

    function fitsSaveRequest(changes, base = workbook, baseChanges) {
        let changeCount = 0;
        for (const cells of changes.values()) changeCount += cells.size;
        if (changeCount > changeLimit) return false;
        const payload = cellChanges(changes, base, baseChanges);
        const characters = payload.reduce((count, change) => count + change.value.length, 0);
        return characters <= requestLimit &&
            new TextEncoder().encode(JSON.stringify({ version: base.version, changes: payload })).length <= requestLimit;
    }

    function applyChanges(worksheet, values) {
        const modified = new Map(pending.get(worksheet.name));
        for (const { address: cellAddress, entry } of values) {
            if (readOnlyCell(worksheet, cellAddress)) {
                setNotice('Cell ' + cellAddress + ' is read-only. The edit could not be applied.');
                return false;
            }
            if (sameEntry(entry, originalEntry(worksheet, cellAddress))) modified.delete(cellAddress);
            else modified.set(cellAddress, entry);
        }
        const next = new Map(pending);
        if (modified.size) next.set(worksheet.name, modified);
        else next.delete(worksheet.name);
        if (!fitsSaveRequest(next) || (submittedChanges && !fitsSaveRequest(changesAfterSave(next), workbook, submittedChanges))) {
            setNotice('Each save supports up to 1,000 cell changes and 256 KiB. Reduce the size of this edit.');
            return false;
        }
        pending = next;
        if (!pending.size && !conflictRequiresReload) saveError = '';
        indexMatches();
        renderGrid(true);
        updateValueBar();
        updateNotice();
        return true;
    }

    function record(values) {
        const changes = values.map(change => {
            const previous = entryAt(currentSheet, change.address);
            return { ...change, previous, entry: { ...change.entry, format: change.entry.format ?? previous.format } };
        }).filter(change => !sameEntry(change.previous, change.entry));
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
        const changes = [];
        for (const cellAddress of selectedAddresses(bounds())) {
            const entry = entryAt(currentSheet, cellAddress);
            if (readOnlyCell(currentSheet, cellAddress)) {
                setNotice('The selection includes read-only cell ' + cellAddress + '.');
                return false;
            }
            if (property === 'numberFormat' && entry.format.numberFormat === 'custom') {
                setNotice(customFormatHelp);
                return false;
            }
            if (entry.format[property] === value) continue;
            const format = { ...entry.format, [property]: value };
            for (const reference of formatReferences[property] ?? []) delete format[reference];
            changes.push({ address: cellAddress, entry: { ...entry, format } });
        }
        setNotice();
        return record(changes);
    }

    function toggleFormat(property, button) {
        if (!button.disabled) applyFormat(property, button.getAttribute('aria-pressed') !== 'true');
    }

    function beginEdit(input, replacement) {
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
            editor.style.top = topOf(active.row) + 'px';
            editor.style.left = leftOf(active.column) + 'px';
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
        extending = enabled;
        extendButton.setAttribute('aria-pressed', enabled);
        element('extend-help').hidden = !enabled;
    }

    extendButton.addEventListener('click', () => {
        if (!finishEdit()) return;
        setExtending(!extending);
        grid.focus({ preventScroll: true });
    });

    const invalidRange = 'Enter a cell or range within A1:AZ500, such as B2 or A1:C10.';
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
            active = cells[0];
            select(cells.at(-1), true, false);
            reveal(active);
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
        const position = positionFromEvent(event);
        if (event.button !== 0 || !position) return;
        event.preventDefault();
        if (!finishEdit()) return;
        leaveGrid = false;
        dragging = true;
        select(position, event.shiftKey || extending, false);
        grid.focus({ preventScroll: true });
    });
    grid.addEventListener('mousemove', event => {
        if (!dragging || !(event.buttons & 1)) return;
        const position = positionFromEvent(event);
        if (position && (position.row !== end.row || position.column !== end.column)) select(position, true, false);
    });
    document.addEventListener('mouseup', () => { dragging = false; });
    // Touch and assistive activation can send a click without a preceding mouse event.
    grid.addEventListener('click', event => {
        if (event.detail !== 0 && event.pointerType !== 'touch') return;
        const position = positionFromEvent(event);
        if (!position || (position.row === end.row && position.column === end.column && !extending)) return;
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
        if (key === 'Tab') {
            const cell = clamp(active.row * columnCount + active.column + (shift ? -1 : 1), rowCount * columnCount);
            select({ row: Math.floor(cell / columnCount), column: cell % columnCount });
            return;
        }
        const extend = (shift || extending) && key !== 'Enter';
        const from = extend ? end : active;
        if (key === 'Home' || key === 'End') {
            const last = key === 'End';
            select({
                row: wholeSheet ? (last ? rowCount - 1 : 0) : from.row,
                column: last ? columnCount - 1 : 0
            }, extend);
            return;
        }
        if (key === 'PageDown' || key === 'PageUp') {
            const page = Math.max(1, Math.floor(grid.clientHeight / rowHeight) - 1);
            select({ ...from, row: clamp(from.row + (key === 'PageDown' ? page : -page), rowCount) }, extend);
            return;
        }
        const [rowDelta, columnDelta] = key === 'Enter' ? [shift ? -1 : 1, 0] : arrows[key];
        select({
            row: clamp(from.row + rowDelta, rowCount),
            column: clamp(from.column + columnDelta, columnCount)
        }, extend);
    }

    function applyRange(top, left, matrix) {
        if (readOnlySheet(currentSheet) || !finishEdit()) return false;
        const width = Math.max(...matrix.map(row => row.length));
        if (top + matrix.length > rowCount || left + width > columnCount) {
            setNotice('The pasted range must fit within A1:AZ500.');
            return false;
        }
        if (matrix.some(row => row.some(value => value.length > cellLengthLimit))) {
            setNotice('A cell can contain up to 32,767 characters.');
            return false;
        }
        const changes = [];
        let skipped = 0;
        matrix.forEach((row, rowOffset) => {
            row.forEach((value, columnOffset) => {
                const cellAddress = address({ row: top + rowOffset, column: left + columnOffset });
                if (readOnlyCell(currentSheet, cellAddress)) skipped++;
                else changes.push({ address: cellAddress, entry: { value, formula: false } });
            });
        });
        if (!record(changes)) return false;
        setNotice(skipped ? 'Skipped ' + skipped + (skipped === 1 ? ' read-only cell.' : ' read-only cells.') : '');
        return true;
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

    function shiftedFormula(value, rows, columns) {
        // Consume strings as whole tokens. In particular, "A1" and the E3 in 1E3 are not references.
        const token = /"(?:[^"]|"")*"|(?<![A-Z0-9_$.])(\$?)[A-Z]{1,2}(\$?)[1-9]\d{0,2}(?![A-Z0-9_])/gi;
        let valid = true;
        const shifted = value.replace(token, (text, fixedColumn, fixedRow) => {
            if (text.startsWith('"')) return text;
            const source = parseAddress(text);
            if (!source) {
                valid = false;
                return text;
            }
            const row = source.row + (fixedRow ? 0 : rows);
            const column = source.column + (fixedColumn ? 0 : columns);
            if (row >= rowCount || column >= columnCount) {
                valid = false;
                return text;
            }
            return fixedColumn + columnNames[column] + fixedRow + (row + 1);
        });
        return valid ? shifted : null;
    }

    function fillSelection(down) {
        if (readOnlySheet(currentSheet) || !finishEdit()) return;
        const { top, bottom, left, right } = bounds();
        const changes = [];
        for (let row = top; row <= bottom; row++) {
            for (let column = left; column <= right; column++) {
                const target = address({ row, column });
                if (readOnlyCell(currentSheet, target)) {
                    setNotice('The selection includes read-only cell ' + target + '. Nothing was filled.');
                    return;
                }
                if (down ? row === top : column === left) continue;
                const source = down ? { row: top, column } : { row, column: left };
                const entry = entryAt(currentSheet, address(source));
                const value = entry.formula ? shiftedFormula(entry.value, row - source.row, column - source.column) : entry.value;
                if (value === null) {
                    setNotice('Filling ' + target + ' would move a reference outside A1:AZ500. Nothing was filled.');
                    return;
                }
                changes.push({ address: target, entry: { value, formula: entry.formula } });
            }
        }
        setNotice();
        if (record(changes)) grid.focus({ preventScroll: true });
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
            const valuesChanged = hasPendingValues(currentSheet);
            const canSum = position => {
                const cellAddress = address(position);
                return cellDisplay(currentSheet, cellAddress, valuesChanged).numeric || entryAt(currentSheet, cellAddress).formula;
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
                setNotice('AutoSum needs a destination within A1:AZ500.');
                return;
            }
            const cellAddress = address(target);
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
        const data = [];
        for (let row = top; row <= bottom; row++) {
            const cells = [];
            for (let column = left; column <= right; column++) {
                const cellAddress = address({ row, column });
                const entry = entryAt(currentSheet, cellAddress);
                if (readOnlyCell(currentSheet, cellAddress) || entry.formula) {
                    setNotice('The selection cannot be sorted because ' + cellAddress + ' is read-only or contains a formula.');
                    return;
                }
                cells.push(entry);
            }
            data.push(cells);
        }
        const sortColumn = active.column - left;
        const keys = data.map(cells => {
            const key = cells[sortColumn].value;
            return { cells, key: isNumber(key) ? Number(key) : key };
        });
        keys.sort(({ key: a }, { key: b }) => {
            if (a === '' || b === '') return Number(a === '') - Number(b === '');
            if (typeof a === 'number' && typeof b === 'number') return direction * (a - b);
            if (typeof a !== typeof b) return direction * (typeof a === 'number' ? -1 : 1);
            return direction * textOrder.compare(a, b);
        });
        const changes = keys.flatMap(({ cells }, offset) => cells.map((entry, columnOffset) => ({
            address: address({ row: top + offset, column: left + columnOffset }),
            entry: { value: entry.value, formula: entry.formula }
        })));
        setNotice();
        if (record(changes)) grid.focus({ preventScroll: true });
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
        matches.clear();
        renderSelection();
        grid.focus({ preventScroll: true });
    }

    const cellIndex = position => position.row * columnCount + position.column;
    const atIndex = index => ({ row: Math.floor(index / columnCount), column: index % columnCount });
    const findPattern = flags => new RegExp(findText.value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), flags);

    function indexMatches() {
        matches.clear();
        replaceResult.textContent = '';
        if (findBar.hidden || !currentSheet || !findText.value) return;
        const pattern = findPattern('iu');
        // Empty cells outside these two maps cannot match a nonempty query.
        const candidates = new Set(currentSheet.cells.keys());
        for (const key of pending.get(currentSheet.name)?.keys() ?? []) candidates.add(key);
        const found = [];
        const valuesChanged = hasPendingValues(currentSheet);
        for (const key of candidates) {
            const display = cellDisplay(currentSheet, key, valuesChanged);
            if (pattern.test(entryAt(currentSheet, key).value) || pattern.test(display.raw) ||
                pattern.test(formattedValue(display, currentSheet.date1904))) {
                const position = parseAddress(key);
                if (position) found.push(cellIndex(position));
            }
        }
        for (const index of found.sort((a, b) => a - b)) matches.set(index, matches.size + 1);
    }

    function updateFindControls() {
        if (findBar.hidden) return;
        const ordinal = matches.get(cellIndex(active));
        findPrevious.disabled = findNext.disabled = !matches.size;
        findResult.textContent = !findText.value ? '' : !matches.size ? 'No matches'
            : ordinal ? ordinal + ' of ' + matches.size : matches.size + ' found';
        toggleReplace.disabled = readOnlySheet(currentSheet);
        if (toggleReplace.disabled) showReplace(false);
        replaceAll.disabled = !matches.size || toggleReplace.disabled;
        const key = address(active);
        replaceButton.disabled = replaceAll.disabled || !ordinal || readOnlyCell(currentSheet, key) || entryAt(currentSheet, key).formula;
    }

    function findCell(direction, includeActive = false) {
        if (!currentSheet || !finishEdit()) return;
        if (!matches.size) {
            updateFindControls();
            renderSelection();
            return;
        }
        const start = cellIndex(active);
        const keys = [...matches.keys()];
        if (direction < 0) keys.reverse();
        const index = keys.find(i => (i - start) * direction >= (includeActive ? 0 : 1)) ?? keys[0];
        select(atIndex(index));
    }

    function replaceMatches(all) {
        if (!currentSheet || readOnlySheet(currentSheet) || !finishEdit() || !matches.size) return;
        const pattern = findPattern('giu');
        const replacement = replaceText.value;
        const changes = [];
        let skipped = 0;
        let characters = 0;
        for (const index of all ? matches.keys() : [cellIndex(active)]) {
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
        }
        setNotice();
        if (!record(changes)) return;
        if (!all) findCell(1);
        replaceResult.textContent = 'Changed ' + changes.length + (changes.length === 1 ? ' cell.' : ' cells.') +
            (skipped ? ' Skipped ' + skipped + '.' : '');
    }

    grid.addEventListener('keydown', event => {
        if (event.target !== grid || event.isComposing || !currentSheet) return;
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
        if (event.altKey && !event.getModifierState('AltGraph')) return;
        if (key === 'Tab' && leaveGrid) {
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
            const { top, bottom, left, right } = bounds();
            applyRange(top, left, Array.from({ length: bottom - top + 1 }, () => Array(right - left + 1).fill('')));
        } else if (key === 'F2' || [...key].length === 1) {
            event.preventDefault();
            if (finishEdit()) beginEdit(editor, key === 'F2' ? undefined : key);
        }
    });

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
        for (let row = top; row <= bottom; row++) {
            const line = [];
            for (let column = left; column <= right; column++) {
                line.push(quoteTsv(entryAt(currentSheet, address({ row, column })).value));
            }
            matrix.push(line.join('\t'));
        }
        event.clipboardData.setData('text/plain', matrix.join('\r\n'));
        event.preventDefault();
    });

    grid.addEventListener('paste', event => {
        if (event.target !== grid || readOnlySheet(currentSheet) || !event.clipboardData) return;
        if (!event.clipboardData.types.includes('text/plain')) return;
        event.preventDefault();
        const matrix = parseTsv(event.clipboardData.getData('text/plain'));
        if (!matrix) {
            setNotice('The pasted range must fit within A1:AZ500.');
            return;
        }
        const { top, left } = bounds();
        if (applyRange(top, left, matrix)) {
            active = { row: top, column: left };
            select({ row: top + matrix.length - 1, column: left + Math.max(...matrix.map(row => row.length)) - 1 }, true, false);
        }
    });

    function indexReadOnlyRanges(ranges) {
        if (!Array.isArray(ranges)) throw new Error('The server returned invalid read-only cell ranges.');
        if (!ranges.length) return null;
        // Each row has one bit per column. A range sets contiguous bits in each row it covers.
        const index = new Uint32Array(rowCount * wordsPerRow);
        for (const { startRow, startColumn, endRow, endColumn } of ranges) {
            if (![startRow, startColumn, endRow, endColumn].every(Number.isInteger) ||
                startRow < 1 || startColumn < 1 || endRow < startRow || endColumn < startColumn ||
                endRow > rowCount || endColumn > columnCount) {
                throw new Error('The server returned invalid read-only cell ranges.');
            }
            const firstColumn = startColumn - 1;
            const lastColumn = endColumn - 1;
            const firstWord = Math.floor(firstColumn / columnsPerWord);
            const lastWord = Math.floor(lastColumn / columnsPerWord);
            for (let word = firstWord; word <= lastWord; word++) {
                const wordStart = word * columnsPerWord;
                const firstBit = Math.max(0, firstColumn - wordStart);
                const lastBit = Math.min(columnsPerWord - 1, lastColumn - wordStart);
                const mask = (0xffffffff << firstBit) & (0xffffffff >>> (columnsPerWord - 1 - lastBit));
                for (let row = startRow - 1; row < endRow; row++) index[row * wordsPerRow + word] |= mask;
            }
        }
        return index;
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
            italic: italic ?? defaultFormat.italic,
            color: color?.toUpperCase() ?? defaultFormat.color,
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
        return {
            ...data,
            sheets: data.sheets.map(worksheet => {
                if (!worksheet.name || sheetNames.has(worksheet.name) || typeof worksheet.readOnly !== 'boolean' ||
                    (worksheet.date1904 != null && typeof worksheet.date1904 !== 'boolean')) {
                    throw new Error('The server returned an invalid worksheet.');
                }
                sheetNames.add(worksheet.name);
                const cells = new Map();
                for (const cell of worksheet.cells) {
                    const position = parseAddress(cell.address);
                    if (!position || address(position) !== cell.address || cells.has(cell.address)) {
                        throw new Error('The server returned an invalid cell address.');
                    }
                    cells.set(cell.address, { ...cell, format: indexFormat(cell.format) });
                }
                return {
                    name: worksheet.name,
                    readOnly: worksheet.readOnly,
                    date1904: worksheet.date1904 === true,
                    readOnlyRows: indexReadOnlyRanges(worksheet.readOnlyRanges),
                    rowFormats: indexAxisFormats(worksheet.rowFormats, rowCount),
                    columnFormats: indexAxisFormats(worksheet.columnFormats, columnCount),
                    cells
                };
            })
        };
    }

    function showWorkbook(data) {
        const name = currentSheet?.name;
        workbook = data;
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
        return Boolean(edit || submittedChanges || conflictRequiresReload || session.recoveryMessage ||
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
        return attempt.post(async () => indexWorkbook(await client.save(base.version, cellChanges(changes, base), base.csrfToken)));
    }

    async function saveWithReconciliation(attempt) {
        try {
            return await postChanges(attempt, workbook, submittedChanges);
        } catch (error) {
            if (error.status !== 409) throw error;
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
        if (submittedChanges || conflictRequiresReload || !workbook?.canEdit || (automatic && (edit || saveError))) return false;
        if (!finishEdit()) return false;
        if (!pending.size) return;
        submittedChanges = pending;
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
            updateValueBar();
            updateControls();
            updateNotice();
        }
    }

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
