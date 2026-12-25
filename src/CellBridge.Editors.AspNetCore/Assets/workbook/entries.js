import { address, parseAddress, validGridRange } from './addresses.js';
import { formatProperties, formatReferences, numberPattern, storedNumberPattern } from './format.js';
import { edits, model } from './state.js';

export const textOrder = new Intl.Collator(undefined, { sensitivity: 'base' });

export const mergeAt = (position, worksheet = model.sheet) => worksheet?.merges.find(({ anchor, bottom, right }) =>
    position.row >= anchor.row && position.row <= bottom &&
    position.column >= anchor.column && position.column <= right);

export function originalFormat(workSheet, cellAddress, cell) {
    if (cell) return cell.format;
    const { row, column } = parseAddress(cellAddress);
    return workSheet.rowFormats.get(row) ?? workSheet.columnFormats.get(column) ?? workSheet.defaultFormat;
}

export function originalEntry(workSheet, cellAddress) {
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

export function entryAt(workSheet, cellAddress) {
    return edits.pending.get(workSheet.name)?.get(cellAddress) ?? originalEntry(workSheet, cellAddress);
}

export function sameValue(first, second) {
    return first.value === second.value && first.formula === second.formula &&
        Boolean(first.numeric) === Boolean(second.numeric) && isBlankEntry(first) === isBlankEntry(second);
}

export function isBlankEntry(entry) {
    return entry.value === '' && !entry.formula && !entry.literalType && !entry.numeric;
}

export function sameEntry(first, second) {
    return sameValue(first, second) && !formatDifference(first.format, second.format);
}

export function sameFormatValue(first, second) {
    // A new border record can contain an unchanged side. Its fingerprint identifies
    // the native color even if editing another side assigned a new source ID.
    return first === second || typeof first === 'object' && first.style === second.style &&
        first.color === second.color && first.sourceFingerprint === second.sourceFingerprint;
}

export function formatDifference(before, after) {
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

export function applyEntryDifference(before, after, target) {
    const format = formatDifference(before.format, after.format);
    const { value, formula, numeric, literalType } = sameValue(before, after) ? target : after;
    return { value, formula, numeric, literalType, format: format ? { ...target.format, ...format } : target.format };
}

export function hasFormulaOutput(cell) {
    return cell?.formula != null || Boolean(cell?.calculated) || cell?.resultType != null || cell?.rawType === 'formula';
}

export function readOnlySheet(workSheet) {
    return !model.workbook?.canEdit || !workSheet || workSheet.readOnly;
}

export function validationAt(workSheet, cellAddress) {
    if (!workSheet.validations?.length) return undefined;
    const { row, column } = parseAddress(cellAddress);
    return workSheet.validations.find(rule => rule.ranges.some(range =>
        row + 1 >= range.startRow && row + 1 <= range.endRow &&
        column + 1 >= range.startColumn && column + 1 <= range.endColumn));
}

export function containsValidation({ top, bottom, left, right }, worksheet = model.sheet) {
    return worksheet.validations.some(rule => rule.ranges.some(({ startRow, endRow, startColumn, endColumn }) =>
        startRow <= bottom + 1 && endRow > top && startColumn <= right + 1 && endColumn > left));
}

// The server can shift literal lists and numeric bounds. A list bound to cells
// or a defined name could also reference the sheet being changed.
export function hasValidationReferences(worksheet) {
    return worksheet.validations.some(rule => rule.choices && !rule.literalList);
}

export function readOnlyCell(workSheet, cellAddress) {
    if (readOnlySheet(workSheet)) return true;
    if (workSheet.internalLinks.has(cellAddress) || workSheet.links.has(cellAddress)) return true;
    const cell = workSheet.cells.get(cellAddress);
    if (cell) return cell.readOnly || cell.fixedImportedResult === true;
    return rangeIndexContains(workSheet.readOnlyRows, cellAddress);
}

export function rangeIndexContains(ranges, cellAddress) {
    if (!ranges.length) return false;
    const { row, column } = parseAddress(cellAddress);
    return ranges.some(range => conditionalRangeContains(range, row, column));
}

export function conditionalRangeContains({ top, left, bottom, right }, row, column) {
    return row >= top && row <= bottom && column >= left && column <= right;
}

export function matchesComparison(number, { operator, first, second }) {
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

export function* selectedAddresses({ top, bottom, left, right }) {
    for (let row = top; row <= bottom; row++) {
        for (let column = left; column <= right; column++) {
            yield address({ row, column });
        }
    }
}

export function* populatedPositions(range) {
    const { cells, name } = model.sheet;
    const changes = edits.pending.get(name);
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

export const validationOperators = {
    between: 'Between', notBetween: 'Not between',
    equal: 'Equal to', notEqual: 'Not equal to',
    lessThan: 'Less than', lessThanOrEqual: 'Less than or equal to',
    greaterThan: 'Greater than', greaterThanOrEqual: 'Greater than or equal to'
};

export function twoValidationBounds(operator) {
    return operator === 'between' || operator === 'notBetween';
}

export function validationInputMode(rule) {
    if (!rule || rule.choices || !['between', 'equal', 'greaterThan', 'greaterThanOrEqual'].includes(rule.operator ?? 'between') ||
        Number(rule.formula1 ?? rule.minimum) < 0) return 'text';
    return rule.decimal || rule.type === 'decimal' ? 'decimal' : 'numeric';
}

export function validationInstruction(rule) {
    if (rule.choices) return 'Choose a value from the list.';
    const operator = rule.operator ?? 'between';
    const condition = validationOperators[operator].toLowerCase() + ' ' + (rule.formula1 ?? rule.minimum) +
        (twoValidationBounds(operator) ? ' and ' + (rule.formula2 ?? rule.maximum) : '');
    return 'Enter a ' + (rule.decimal || rule.type === 'decimal' ? 'number' : 'whole number') + ' ' + condition + '.';
}

export function matchingChoice(rule, { value, numeric }) {
    if (!numeric) return rule.choices.includes(value) ? value : undefined;
    if (rule.literalList)
        return rule.choices.find(choice => isEditedNumber(choice) && Number(choice) === Number(value));
}

export function validationAcceptsEntry(rule, entry) {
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

export function sameNumberPreset(first, second) {
    return first.numberFormat === second.numberFormat && first.numberCode === second.numberCode &&
        (first.decimals ?? 2) === (second.decimals ?? 2) &&
        (first.currency ?? 'USD') === (second.currency ?? 'USD') && Boolean(first.grouped) === Boolean(second.grouped);
}

export function isNumber(value) {
    return numberPattern.test(value) && Number.isFinite(Number(value));
}

export function isEditedNumber(value) {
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

export function hasCanonicalNumberSpelling(value) {
    const number = Number(value);
    if (Object.is(number, -0)) return value === '-0';
    const magnitude = Math.abs(number);
    if (magnitude === 0 || magnitude >= 1e-4 && magnitude < 1e17) return value === String(number);
    // ExcelCellValue.Number uses .NET's invariant round-trip format.
    const [mantissa, exponent] = number.toExponential().split('e');
    return value === mantissa + 'E' + exponent[0] + exponent.slice(1).padStart(2, '0');
}

export function inputIsNumber(worksheet, cellAddress, value) {
    if (!isEditedNumber(value)) return false;
    const validation = validationAt(worksheet, cellAddress);
    return !validation?.choices || validation.literalList;
}

export function cannotWriteNumber(entry) {
    return entry.numeric && (entry.literalType === 'number'
        ? entry.value.length > 32 || !fitsExcelNumber(entry.value, true) : !isEditedNumber(entry.value));
}

export function numberPrecisionMessage(cellAddress) {
    return 'The edit at ' + cellAddress + ' would require saving a stored number outside the browser\'s supported numeric limits. Use Excel for this edit.';
}

export function rangeHasMerges(worksheet, { top, bottom, left, right }) {
    return worksheet.merges.some(merge => merge.anchor.row <= bottom && merge.bottom >= top &&
        merge.anchor.column <= right && merge.right >= left);
}

export function tableAt({ row, column }) {
    return model.sheet.layout?.tables?.find(({ range }) => validGridRange(range) &&
        range.startRow <= row + 1 && range.endRow >= row + 1 &&
        range.startColumn <= column + 1 && range.endColumn >= column + 1);
}

export function isTableHeader(table, first, last) {
    return table?.header && first.row === table.range.startRow - 1 &&
        first.row === last.row && first.column === last.column;
}

export function overlapsTable({ first, last }) {
    return model.sheet.layout?.tables?.some(({ range }) => validGridRange(range) &&
        range.startRow <= last.row + 1 && range.endRow >= first.row + 1 &&
        range.startColumn <= last.column + 1 && range.endColumn >= first.column + 1);
}
