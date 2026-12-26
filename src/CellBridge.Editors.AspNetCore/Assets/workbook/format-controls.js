import { canEditSelection } from './actions.js';
import { address } from './addresses.js';
import { decimalCount } from './display.js';
import {
    alignmentButtons, alignments, applyBorder, borderColor, borderEdge, borderStyle, colorTools, currencyButton, decreaseDecimal,
    element, fontInputs, fontMenus, formatError, formatPanel, formatToggles, formatToolsButton, groupDigits,
    increaseDecimal, indentInput, inspector, noFillButton, numberCodeInput, numberFormat, percentStyle, resetFontButtons
} from './elements.js';
import {
    containsValidation, entryAt, populatedPositions, readOnlyCell, sameFormatValue, selectedAddresses
} from './entries.js';
import {
    borderStrokes, customCodeHelp, customFormatHelp, defaultFormat, formatProperties, hexColor,
    unsupportedBorder, unsupportedNumberFormat
} from './format.js';
import { bounds, hasVisibleSelection } from './geometry.js';
import { cursor, model } from './state.js';

export const unsupportedSelectionEdges = new Set();

const mixedFormat = Symbol('mixed');

export function updateFormatControls(resetBorder = false) {
    const visible = hasVisibleSelection();
    const format = visible ? entryAt(model.sheet, address(cursor.active)).format : defaultFormat;
    const selection = { ...format };
    let disabled = !inspector.hidden || !canEditSelection();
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
    let previousFormat;
    function observe(entry, key) {
        custom ||= entry.numberFormat === 'custom';
        date ||= entry.numberFormat === 'date';
        // Once two precisions differ, neither limit applies to the whole selection.
        if (!disabled && !custom && !date && minDecimals >= maxDecimals) {
            const digits = decimalCount(entry, key);
            minDecimals = Math.min(minDecimals, digits);
            maxDecimals = Math.max(maxDecimals, digits);
        }
        // Indexed cells share immutable formats. General precision above can
        // still differ by value even when the format is the same.
        if (entry === previousFormat) return;
        previousFormat = entry;
        unsupportedCode ||= unsupportedNumberFormat(entry);
        if (selection.numberCode !== entry.numberCode) selection.numberCode = mixedFormat;
        hasCurrency ||= entry.numberFormat === 'currency';
        if (grouped !== (Boolean(entry.grouped) || entry.numberFormat === 'currency')) grouped = mixedFormat;
        if (currency !== (entry.currency ?? 'USD')) currency = mixedFormat;
        hasFill ||= entry.fill !== 'none';
        for (const property of formatProperties) {
            if (entry[property] === unsupportedBorder) unsupportedSelectionEdges.add(property);
            if (!sameFormatValue(selection[property], entry[property])) selection[property] = mixedFormat;
        }
    }
    if (visible) {
        const range = bounds();
        const { top, bottom, left, right } = range;
        const { cells, rowFormats, columnFormats } = model.sheet;
        const countsByRow = new Map();
        const countsByColumn = new Uint32Array(right - left + 1);
        disabled ||= containsValidation(range);
        let populated = 0;
        for (const { key, row, column } of populatedPositions(range)) {
            observe(entryAt(model.sheet, key).format, key);
            disabled ||= readOnlyCell(model.sheet, key);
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
                observe(columnFormats.get(column) ?? model.sheet.defaultFormat);
        }
        disabled ||= model.sheet.readOnlyRows.some(restricted => {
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
        if (property === 'horizontal') select.title = 'Horizontal alignment: ' + select.selectedOptions[0].label;
    }
    for (const button of alignmentButtons) {
        const axis = button.dataset.horizontal ? 'horizontal' : 'vertical';
        button.disabled = disabled;
        button.setAttribute('aria-pressed', selection[axis] === mixedFormat ? 'mixed' : String(selection[axis] === button.dataset[axis]));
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
    percentStyle.disabled = numberFormat.disabled;
    percentStyle.setAttribute('aria-pressed', mixedCode ? 'mixed' : String(selection.numberFormat === 'percent'));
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
    for (const { property, label, wrapper, button, input } of colorTools) {
        const selected = selection[property] === mixedFormat ? 'mixed' : selection[property];
        // Fill keeps the last choice in its picker, even on a mixed or unfilled selection.
        if (!input.hasAttribute('data-color-remembered'))
            input.value = hexColor.test(format[property]) ? format[property] : input.defaultValue;
        const swatch = input.value.toUpperCase();
        const state = selected === 'mixed' ? 'Mixed ' + label + 's. '
            : selected === 'none' ? 'No fill. ' : selected === 'unsupported' ? 'Unsupported fill. ' : '';
        input.disabled = button.disabled = disabled;
        input.setAttribute('aria-label', state + 'Choose ' + label);
        input.parentElement.title = state + 'Choose ' + label;
        button.title = state + 'Apply ' + label + ' ' + swatch;
        button.setAttribute('aria-label', button.title);
        wrapper.dataset.state = hexColor.test(selected) ? 'color' : selected;
        wrapper.style.setProperty('--swatch', swatch);
    }
}

export function updateBorderActions() {
    const stroke = Object.hasOwn(borderStrokes, borderStyle.value);
    borderColor.disabled = borderStyle.disabled || !stroke;
    applyBorder.disabled = borderStyle.disabled || !stroke && borderStyle.value !== 'none';
}
