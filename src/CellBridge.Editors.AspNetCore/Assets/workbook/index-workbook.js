import {
    address, columnCount, gridBounds, parseAddress, rangeLabel, rowCount, validGridRange
} from './addresses.js';
import { hasFormulaOutput, isEditedNumber, mergeAt, twoValidationBounds, validationOperators } from './entries.js';
import {
    alignmentValues, currencyNames, decimalPresets, defaultFormat, fingerprintPattern, hexColor,
    importedBorder, isFormatId, tableStyles, validFontSize, validNumberCode
} from './format.js';
import { namedRangeKey, visibleAddressPosition } from './names.js';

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

export function validValidationBound(text, decimal) {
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

export function indexRanges(ranges, description) {
    if (!Array.isArray(ranges) || ranges.some(range => !range || !validGridRange(range)))
        throw new Error('The server returned invalid ' + description + ' ranges.');
    return ranges.map(gridBounds);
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

export function safeWebAddress(value) {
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

export function noteError(text) {
    if (text.length > 4096) return 'Use up to 4,096 characters.';
    if (/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ud800-\udfff\ufffe\uffff]/u.test(text))
        return 'Remove unsupported characters from the note.';
    return text.trim() ? '' : 'Enter note text.';
}

export function indexWorkbook(data) {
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
