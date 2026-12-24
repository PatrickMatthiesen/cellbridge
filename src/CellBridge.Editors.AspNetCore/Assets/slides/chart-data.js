import { historyShape } from './identity.js';

export const chartEdits = ['chartPoint', 'chartLabel', 'chartSeries'];

export function editableChartSeries(shape) {
    const ids = shape?.chartSeriesIds;
    if (Array.isArray(ids) && Array.isArray(shape.chart?.series) && ids.length === shape.chart.series.length &&
        ids.every(id => Number.isSafeInteger(id) && id >= 0) && new Set(ids).size === ids.length) return ids;
}

// Appearance permissions are indexed by rendered column, independently of native data series IDs.
export function seriesStyle(shape, index) {
    const permissions = shape?.chartSeriesEdits;
    const series = shape?.chart?.series?.[index];
    if (!series || !Number.isInteger(index) || index < 0) return;
    const style = {};
    if (Array.isArray(permissions?.colors) && permissions.colors.includes(index))
        style.color = window.CellBridgeWorkbookCharts.seriesColor(series, index).toUpperCase();
    if (shape.chart.kind === 'line' && Array.isArray(permissions?.lines) && permissions.lines.includes(index)) {
        style.dashed = Boolean(series.dashed);
        style.markers = Boolean(series.markers);
    }
    if (Object.keys(style).length) return style;
}

export function chartValue(slides, action) {
    const label = action.edit === 'chartLabel';
    if (!Number.isSafeInteger(action.slideId) || action.slideId <= 0 ||
        !Number.isSafeInteger(action.shape) || action.shape <= 0) return;
    const { shape } = historyShape(slides, action);
    if (action.edit === 'chartSeries') return seriesStyle(shape, action.series);
    if (!(label && action.point == null) && (!Number.isSafeInteger(action.point) || action.point < 0)) return;
    const position = editableChartSeries(shape)?.indexOf(action.series);
    if (!(position >= 0)) return;
    const permissions = shape.chartLabelEdits;
    if (label && action.point == null) {
        if (Array.isArray(permissions?.seriesNames) && permissions.seriesNames.includes(action.series))
            return shape.chart.series[position]?.name;
        return;
    }
    if (!Array.isArray(shape.chart.labels) || typeof shape.chart.labels[action.point] !== 'string') return;
    if (label) {
        if (permissions?.categorySeries === action.series && Array.isArray(permissions.categoryPoints) &&
            permissions.categoryPoints.includes(action.point)) return shape.chart.labels[action.point];
        return;
    }
    const values = shape.chart.series[position]?.values;
    const value = Array.isArray(values) ? values[action.point] : undefined;
    if (Number.isFinite(value) && parseChartPoint(String(value), false)?.significantDigits <= 15) return value;
}

export const chartDecimalSeparator = new Intl.NumberFormat().formatToParts(1.1).find(part => part.type === 'decimal').value;
export const chartNumberFormat = /^0(?:\.(0{1,4}))?(%|"([^"]{1,12})")?$/;

export function chartPointText(value, percent) {
    if (!percent) return String(value);
    // Shift the decimal point in text to keep the raw number's round-trip precision.
    const [mantissa, exponent = '0'] = String(Math.abs(value)).split('e');
    const [whole, fraction = ''] = mantissa.split('.');
    const digits = whole + fraction;
    const decimal = whole.length + Number(exponent) + 2;
    const sign = value < 0 ? '-' : '';
    if (decimal <= 0 || decimal > 21) return sign + mantissa + 'e' + (Number(exponent) + 2);
    const shifted = digits.padEnd(decimal, '0');
    return sign + shifted.slice(0, decimal).replace(/^0+(?=\d)/, '') +
        (decimal < digits.length ? '.' + shifted.slice(decimal) : '');
}

export function parseChartPoint(text, percent) {
    const number = text.trim().replace(chartDecimalSeparator, '.');
    const literal = percent && number.endsWith('%') ? number.slice(0, -1).trimEnd() : number;
    const parts = /^([+-]?)(\d*)(?:\.(\d*))?(?:e([+-]?\d+))?$/i.exec(literal);
    if (!parts || !(parts[2] || parts[3])) return;
    const [, sign, whole, fraction = '', exponent = '0'] = parts;
    const digits = (whole + fraction).replace(/^0+/, '');
    const significantDigits = digits.replace(/0+$/, '').length;
    const power = Number(exponent) - fraction.length - (percent ? 2 : 0);
    const value = Number(sign + (digits || '0') + 'e' + power);
    if (Number.isFinite(value) && Math.abs(value) <= 1e100 &&
        (!significantDigits || Math.abs(value) >= 2.2250738585072014e-308)) return { value, significantDigits };
}
