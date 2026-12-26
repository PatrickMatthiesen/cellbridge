import { workbookSummary } from '../workbook-summary.js';
import { address } from './addresses.js';
import { element, grid } from './elements.js';
import { entryAt, hasFormulaOutput, isNumber, originalEntry, populatedPositions, sameValue } from './entries.js';
import { dateSerial, generalNumber } from './format.js';
import { hasVisibleSelection, heightOf } from './geometry.js';
import { cursor, edits, model } from './state.js';

const formulaResultStatus = element('formula-result-status');
const sheetCalculationStatus = element('sheet-calculation-status');

function updatingFormulaResult(worksheet, cellAddress, resultState) {
    const fallback = edits.calculation?.displayResults;
    if (!fallback || (resultState !== 'pending' && resultState !== 'stale')) return undefined;
    const entry = entryAt(worksheet, cellAddress);
    const saved = worksheet.cells.get(cellAddress);
    const previous = fallback.changes?.get(worksheet.name)?.get(cellAddress);
    if (!entry.formula || entry.value !== (previous ? previous.formula && previous.value : saved?.formula)) return undefined;
    const result = fallback.sheets ? fallback.sheets.get(worksheet.name)?.cells.get(cellAddress)
        : saved?.calculated ? saved : undefined;
    return result?.resultType != null ? result : undefined;
}

export function dateEntry(value, format, worksheet, cellAddress) {
    const serial = dateSerial(value, worksheet.date1904);
    if (serial != null) return { value: String(serial), numeric: true, formula: false,
        format: changeNumberPreset(format, cellAddress, 'date') };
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
export const updatingFormulaMessage = 'Updating formula. Showing the previous result.';

function calculationState(worksheet) {
    return edits.calculation?.sheets?.has(worksheet.name) ? undefined : edits.calculation?.state;
}

export function updateCalculationStatus() {
    const state = model.sheet && calculationState(model.sheet);
    const selectedAddress = model.sheet && hasVisibleSelection() && address(cursor.active);
    const selected = selectedAddress && cellDisplay(model.sheet, selectedAddress).resultState;
    const updating = updatingFormulaResult(model.sheet, selectedAddress, selected);
    const message = updating ? updatingFormulaMessage : formulaResultMessages[selected] ?? '';
    if (formulaResultStatus.textContent !== message) formulaResultStatus.textContent = message;
    grid.classList.toggle('preview-unresolved', Boolean(state));

    const sheetLimited = edits.calculation?.sheets?.get(model.sheet?.name)?.hasLimitedCalculations ??
        model.sheet?.hasLimitedCalculations;
    const workbookLimited = edits.calculation?.hasLimitedCalculations ?? model.workbook?.hasLimitedCalculations;
    const limited = sheetLimited || model.sheet?.validations.length > 0 && workbookLimited;
    const previewMessage = state === selected ? '' : state === 'stale' && edits.calculation.displayResults
        ? 'Waiting for the workbook save to update formulas.' : calculationMessages[state] ?? '';
    const fixedCount = model.workbook?.fixedImportedResultCount;
    const fixedMessage = fixedCount === 1 ? '1 imported result in this workbook does not recalculate.'
        : fixedCount ? fixedCount + ' imported results in this workbook do not recalculate.' : '';
    const hint = [previewMessage, limited ? 'Some calculations may need Excel.' : '', fixedMessage].filter(Boolean).join(' ');
    if (sheetCalculationStatus.textContent !== hint) sheetCalculationStatus.textContent = hint;
}

export function cellDisplay(workSheet, cellAddress) {
    const cell = workSheet.cells.get(cellAddress);
    const original = originalEntry(workSheet, cellAddress);
    const entry = edits.pending.get(workSheet.name)?.get(cellAddress) ?? original;
    const edited = !sameValue(entry, original);
    const formulaOutput = entry.formula || !edited && hasFormulaOutput(cell);
    if (formulaOutput) {
        const fixed = !edited && cell?.fixedImportedResult === true;
        const result = fixed ? cell : edits.calculation ? edits.calculation.sheets?.get(workSheet.name)?.cells.get(cellAddress)
            : cell?.calculated || cell?.resultType != null ? cell : undefined;
        const raw = result?.value ?? (entry.formula || !edits.calculation ? entry.value : '');
        let resultState;
        if (fixed) resultState = 'fixed';
        else if (!result) resultState = calculationState(workSheet) ?? 'unavailable';
        else if (!edits.calculation && !cell.calculated) resultState = 'saved';
        return { raw, numeric: result?.resultType === 'number' && isNumber(raw), format: entry.format,
            rawType: result?.resultType ?? 'formula', resultState, formulaOutput };
    }
    const raw = entry.value;
    const numeric = entry.numeric && raw.trim() !== '' && Number.isFinite(Number(raw));
    return { raw, numeric, format: entry.format, rawType: edited ? entry.literalType ?? null : cell?.rawType };
}

export function displayedResult(logical, cellAddress) {
    const result = updatingFormulaResult(model.sheet, cellAddress, logical.resultState);
    return result ? { ...logical, raw: result.value, rawType: result.resultType,
        numeric: result.resultType === 'number' && isNumber(result.value) } : logical;
}

function* selectedValues(range) {
    const changes = edits.pending.get(model.sheet.name);
    for (const { key, row } of populatedPositions(range)) {
        if (cursor.filterView && !heightOf(row)) continue;
        const cell = model.sheet.cells.get(key);
        yield cell && !hasFormulaOutput(cell) && !changes?.has(key) ? cell.value : cellDisplay(model.sheet, key).raw;
    }
}

export function updateSummary(range) {
    const { top, bottom, left, right } = range;
    const summary = element('summary');
    const selection = !hasVisibleSelection() || (top === bottom && left === right)
        ? null : workbookSummary(selectedValues(range));
    // Let a narrow status bar wrap between complete label/value pairs.
    const text = selection?.text ?? '';
    if (summary.textContent !== text) {
        summary.replaceChildren();
        if (text) for (const part of text.split(' · ')) {
            if (summary.firstChild) summary.append(' · ');
            const metric = document.createElement('span');
            metric.textContent = part;
            summary.append(metric);
        }
    }
    summary.title = selection?.title ?? '';
}

export function decimalCount(format, key) {
    if (format.numberFormat !== 'general') return format.decimals ?? 2;
    if (!key) return 0;
    const { raw, numeric } = cellDisplay(model.sheet, key);
    if (!numeric || Number.isInteger(Number(raw))) return 0;
    const [mantissa, exponent = 0] = generalNumber(Number(raw), 15).split('E');
    return Math.min(15, Math.max(0, (mantissa.split('.')[1]?.length ?? 0) - Number(exponent)));
}

export function changeNumberPreset(format, cellAddress, action) {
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
