import { address, columnCount, gridRange, rangeAddress, rowCount } from './addresses.js';
import { record } from './cells.js';
import { canPasteSelection, updateClipboardControls } from './controls.js';
import { cellDisplay } from './display.js';
import { reportSkipped, setNotice } from './draft.js';
import { copyCellsButton, grid, pasteButtons, pasteTextButton, pasteToolsButton } from './elements.js';
import {
    entryAt, hasFormulaOutput, isEditedNumber, readOnlyCell, readOnlySheet, validationAt
} from './entries.js';
import {
    borderProperties, decoration, formatReferences, hexColor, unsupportedNumberFormat, validFontName
} from './format.js';
import { finishEdit, finishSelectionEdit } from './formulas.js';
import { bounds, cellVisible, hasVisibleSelection, heightOf, positionVisible } from './geometry.js';
import { cellLengthLimit, changeLimit, requestLimit } from './limits.js';
import { showSelection } from './selection.js';
import { shiftedFormula } from './shift-formula.js';
import { authoring, cursor, edits, inputState, model, transfer } from './state.js';

const workbookClipboardType = 'application/x-cellbridge-workbook-range';

function applyRange(top, left, matrix, copied, mode) {
    if (readOnlySheet(model.sheet) || !finishEdit()) return;
    const width = Math.max(...matrix.map(row => row.length));
    const first = { row: top, column: left };
    const [rows, columns] = mode === 'transpose' ? [width, matrix.length] : [matrix.length, width];
    const last = { row: top + rows - 1, column: left + columns - 1 };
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
    cursor.active = cellVisible(first) ? first : result.firstWritable ?? first;
    cursor.end = { ...last, rangeOrigin: first };
    showSelection(cursor.active);
    reportSkipped(result.skipped);
}

function* pasteChanges(top, left, matrix, width, copied, result, mode) {
    for (const [rowOffset, row] of matrix.entries()) {
        for (const [columnOffset, text] of row.entries()) {
            // Read the original snapshot in order, even when the destination overlaps the source.
            const position = mode === 'transpose'
                ? { row: top + columnOffset, column: left + rowOffset }
                : { row: top + rowOffset, column: left + columnOffset };
            const cellAddress = address(position);
            if (!positionVisible(position)) {
                setNotice('Paste needs a visible destination range. Check ' + cellAddress + '. Nothing was pasted.');
                yield null;
                return;
            }
            if (!cellVisible(position) || readOnlyCell(model.sheet, cellAddress) ||
                mode === 'formatting' && validationAt(model.sheet, cellAddress)) {
                result.skipped++;
                continue;
            }
            result.firstWritable ??= position;
            const offset = rowOffset * width + columnOffset;
            const format = copied && mode !== 'values' ? pasteCellFormat(cellAddress, copied.formats[offset]) : undefined;
            if (mode === 'formatting') {
                yield { address: cellAddress, entry: { ...entryAt(model.sheet, cellAddress), format } };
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
            const value = formula ? shiftedFormula(text, position.row - copied.sourceRows[rowOffset],
                position.column - (copied.left + columnOffset)) : text;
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
    if (validationAt(model.sheet, cellAddress)) return;
    const target = entryAt(model.sheet, cellAddress).format;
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
        if (cursor.filterView && !heightOf(row)) continue;
        sourceRows.push(row);
        const line = [];
        if (html) html += '<tr>';
        for (let column = left; column <= right; column++) {
            const key = address({ row, column });
            const entry = entryAt(model.sheet, key);
            const offset = matrix.length * width + column - left;
            if (entry.formula || hasFormulaOutput(model.sheet.cells.get(key))) {
                const display = cellDisplay(model.sheet, key);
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
    const source = model.sheet.name + '!' + rangeAddress({ row: top, column: left }, { row: bottom, column: right });
    return { text, token, sourceRows, left, formulas, results, literals, formats, source };
}

function gridClipboardTarget(event) {
    // Firefox dispatches native clipboard events on body for a focused non-editable grid.
    return event.target === grid || (event.target === document.body && document.activeElement === grid &&
        document.getSelection()?.isCollapsed);
}

function rememberCopy(snapshot) {
    transfer.copiedRange = snapshot;
    transfer.pasteTextTarget = undefined;
    updateClipboardControls();
}

export async function copySelection() {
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
        await navigator.clipboard.writeText(transfer.copiedRange.text);
    } catch {
        setNotice('Use Paste copied cells here, or Ctrl+C or Command+C to copy to the system clipboard.');
    }
}

export function pasteCopiedCells(mode) {
    if (!transfer.copiedRange || !canPasteSelection() || !finishSelectionEdit()) return;
    const { top, left } = bounds();
    transfer.pasteTextTarget = undefined;
    pasteClipboardText(top, left, transfer.copiedRange.text, transfer.copiedRange, mode);
}

export async function pasteSelectionText() {
    if (!canPasteSelection() || !finishSelectionEdit()) return;
    const target = { worksheet: model.sheet, version: model.workbook.version, pending: edits.pending };
    transfer.pasteTextTarget = target;
    const { top, left } = bounds();
    let text;
    let blocked = false;
    try {
        text = await navigator.clipboard.readText();
    } catch {
        blocked = true;
    }
    if (transfer.pasteTextTarget !== target) return;
    transfer.pasteTextTarget = undefined;
    if (model.sheet !== target.worksheet || model.workbook.version !== target.version || edits.pending !== target.pending ||
        !canPasteSelection() || inputState.edit || top !== bounds().top || left !== bounds().left) return;
    if (blocked) {
        setNotice('Clipboard access is unavailable. Use Ctrl+V or Command+V to paste.');
    } else if (typeof text !== 'string' || text.length === 0) {
        setNotice('The clipboard has no text to paste.');
    } else {
        if (transfer.copiedRange && text !== transfer.copiedRange.text) rememberCopy();
        pasteClipboardText(top, left, text);
    }
}

function pasteClipboardText(top, left, text, copied, mode) {
    const matrix = parseTsv(copied?.text ?? text, Boolean(copied));
    if (!matrix) {
        setNotice('The pasted range must fit within ' + gridRange + '.');
        return;
    }
    applyRange(top, left, matrix, copied, mode);
}

export function bindClipboard() {
    document.addEventListener('cut', () => rememberCopy());
    document.addEventListener('copy', event => {
        if (!gridClipboardTarget(event) || !model.sheet || !event.clipboardData || !hasVisibleSelection()) {
            rememberCopy();
            return;
        }
        rememberCopy(selectionClipboardData(event.clipboardData));
        event.preventDefault();
    });

    document.addEventListener('paste', event => {
        if (!gridClipboardTarget(event)) {
            rememberCopy();
            return;
        }
        if (readOnlySheet(model.sheet) || !event.clipboardData || authoring.applying) return;
        const text = event.clipboardData.getData('text/plain');
        const token = event.clipboardData.getData(workbookClipboardType);
        // Never import clipboard markup. Match the current copy and read formats only from its local snapshot.
        const sameCopy = transfer.copiedRange?.token &&
            (text === transfer.copiedRange.text || text.replaceAll('\r\n', '\n') === transfer.copiedRange.text.replaceAll('\r\n', '\n')) &&
            (token ? token === transfer.copiedRange.token : event.clipboardData.getData('text/html')
                .slice(0, 2048).includes(`data-cellbridge-range="${transfer.copiedRange.token}"`));
        if (!sameCopy) {
            rememberCopy();
            if (!event.clipboardData.types.includes('text/plain')) return;
        }
        event.preventDefault();
        transfer.pasteTextTarget = undefined;
        const { top, left } = bounds();
        pasteClipboardText(top, left, text, sameCopy ? transfer.copiedRange : undefined);
    });

    copyCellsButton.addEventListener('click', copySelection);
    for (const [mode, button] of Object.entries(pasteButtons)) {
        button.addEventListener('click', () => {
            pasteToolsButton.setAttribute('aria-expanded', 'false');
            pasteCopiedCells(mode);
            if (!inputState.edit) grid.focus({ preventScroll: true });
        });
    }
    pasteTextButton.addEventListener('click', () => {
        pasteToolsButton.setAttribute('aria-expanded', 'false');
        void pasteSelectionText();
        if (!inputState.edit) grid.focus({ preventScroll: true });
    });
}
