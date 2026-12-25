export const alignmentValues = {
    horizontal: ['general', 'left', 'center', 'right', 'justify'],
    vertical: ['top', 'center', 'bottom']
};

export const numberPattern = /^[+-]?(?:(?:0|[1-9]\d*)(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
export const storedNumberPattern = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;

export const borderProperties = ['borderTop', 'borderRight', 'borderBottom', 'borderLeft'];
export const borderStrokes = {
    thin: '1px solid', medium: '2px solid', thick: '3px solid', hair: '1px solid', double: '3px double',
    dotted: '1px dotted', dashed: '1px dashed', dashDot: '1px dashed', dashDotDot: '1px dashed',
    mediumDashed: '2px dashed', mediumDashDot: '2px dashed', mediumDashDotDot: '2px dashed', slantDashDot: '2px dashed'
};
export const noBorder = { style: 'none' };
export const unsupportedBorder = { style: 'unsupported' };

export const defaultFormat = {
    bold: false, italic: false, color: '#000000', fill: 'none', numberFormat: 'general',
    indent: 0, borderTop: noBorder, borderRight: noBorder, borderBottom: noBorder, borderLeft: noBorder,
    underline: false, strike: false, wrap: false, horizontal: 'general', vertical: 'bottom', fontName: '', fontSize: 0
};

export const tableStyles = new Map([
    ['TableStyleMedium2', { header: '#156082', stripe: '#C0E6F5' }],
    ['TableStyleMedium4', { header: '#196B24', stripe: '#C1F0C8' }],
    ['TableStyleMedium9', { header: '#156082', stripe: '#83CCEB', body: '#C0E6F5' }],
    ['TableStyleLight1', { header: '#FFFFFF', stripe: '#D9D9D9', text: '#000000' }]
]);
export const formatProperties = Object.keys(defaultFormat);
export const formatReferences = {
    fill: ['fillId', 'fillFingerprint'],
    numberFormat: ['numberFormatId', 'numberCode', 'decimals', 'currency', 'grouped']
};
export const hexColor = /^#[0-9a-f]{6}$/i;

export const fingerprintPattern = /^[0-9a-f]{64}$/;
export const currencyNames = {
    USD: 'US dollar', EUR: 'Euro', GBP: 'British pound', DKK: 'Danish krone',
    SEK: 'Swedish krona', NOK: 'Norwegian krone', JPY: 'Japanese yen', CAD: 'Canadian dollar',
    AUD: 'Australian dollar', CHF: 'Swiss franc', INR: 'Indian rupee', CNY: 'Chinese yuan'
};
const currencySymbols = { USD: '$', EUR: '€', GBP: '£', INR: '₹' };
export const decimalPresets = new Set(['number', 'percent', 'currency']);
const numberFormats = new Map();
const customNumberFormats = new Map();

const dateEpoch = Date.UTC(1899, 11, 31);
const dateEpoch1904 = Date.UTC(1904, 0, 1);
const shortMonths = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const millisecondsPerDay = 86400000;
export const customFormatHelp = 'Use Excel to change this unsupported number format.';
export const customCodeHelp = 'Edit the custom number code in Format or choose a preset.';

export function displayDate(number, date1904, fallback) {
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
export function dateSerial(text, date1904) {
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

export function validNumberCode(code) {
    return typeof code === 'string' && code.length <= 64 && !/[\p{Cc}\p{Cs}\ufffe\uffff]/u.test(code) &&
        (code === 'mmm' || code === 'dd mmm yyyy' || Boolean(numberSections(code)));
}

export function unsupportedNumberFormat(format) {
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

export function formattedValue({ raw, numeric, format, rawType }, date1904, numberCode) {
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

export function generalNumber(number, precision) {
    return String(Number(number.toPrecision(precision))).replace('e', 'E');
}

export function fitNumber(number, full, fits) {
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

export function decoration(format) {
    return [format.underline && 'underline', format.strike && 'line-through'].filter(Boolean).join(' ');
}

export function isFormatId(id) {
    return Number.isInteger(id) && id >= 0 && id <= 0xffffffff;
}

export function validFontName(value) {
    return value === '' || typeof value === 'string' && value.length <= 128 && value === value.trim() &&
        /[\p{L}\p{Nd}]/u.test(value) && /^[\p{L}\p{Nd}\p{M} ._'&+@()-]+$/u.test(value);
}

export function validFontSize(value) {
    return value === 0 || Number.isFinite(value) && value >= 1 && value <= 409;
}

export function importedBorder(stroke) {
    if (!stroke) return noBorder;
    const { style, color, sourceId, sourceFingerprint } = stroke;
    if (style === 'none') return noBorder;
    if (!Object.hasOwn(borderStrokes, style) || color != null && !hexColor.test(color) ||
        (sourceId != null || sourceFingerprint != null) &&
        (!isFormatId(sourceId) || !fingerprintPattern.test(sourceFingerprint))) return unsupportedBorder;
    return { style, color: color?.toUpperCase(), sourceId: sourceId ?? undefined, sourceFingerprint: sourceFingerprint ?? undefined };
}
