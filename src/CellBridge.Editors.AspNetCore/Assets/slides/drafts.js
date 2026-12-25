import { chartDecimalSeparator, parseChartPoint } from './chart-data.js';
import { chartField, gradientForm, paintTools, pictureAlt, seriesFields, sizeInput, textTools } from './dom.js';
import { drafts } from './state.js';

export function sizeDraft() {
    return document.activeElement === sizeInput && (sizeInput.validity.badInput || sizeInput.value !== drafts.displayedSize);
}

export function textLayoutDraft() {
    const control = document.activeElement;
    return control?.type === 'number' && textTools.contains(control) &&
        (control.validity.badInput || control.value !== control.defaultValue);
}

export function cellDraftDirty() {
    return Boolean(drafts.cell && drafts.cell.field.value !== drafts.cell.initial);
}

export function chartDraftDirty() {
    if (!drafts.chart) return false;
    if (drafts.chart.address.edit === 'chartSeries') return Object.keys(seriesChanges()).length > 0;
    const { expected, exact, percent } = drafts.chart;
    const text = chartField.value;
    if (drafts.chart.address.edit === 'chartLabel') return text !== expected;
    const parsed = parseChartPoint(text, percent);
    return text.trim().replace(chartDecimalSeparator, '.') !== exact &&
        !(parsed?.significantDigits <= 15 && parsed.value === expected);
}

export function changedDialogFields(baseline) {
    return baseline.some(([field, value]) => field.validity.badInput || field.value !== value);
}

export function seriesChanges() {
    const changes = {};
    for (const [key, initial] of Object.entries(drafts.chart.expected)) {
        const field = seriesFields[key];
        const value = key === 'color' ? field.value.toUpperCase() : field.checked;
        if (value !== initial) changes[key] = value;
    }
    return changes;
}

export function lineStyleValues(drawing) {
    return {
        width: Number(drawing.strokeWidth.toFixed(5)),
        dash: drawing.customDash ? '' : drawing.dash ?? 'solid',
        head: drawing.head ?? 'none', tail: drawing.tail ?? 'none',
    };
}

export function paintDraftDirty() {
    return Boolean(drafts.paint && paintTools.open && (drafts.paint.hex.value !== drafts.paint.initial ||
        drafts.paint.gradient && (gradientForm.matches(':invalid') ||
            JSON.stringify(drafts.paint.gradient) !== drafts.paint.initialGradient)));
}

export function pictureDraftDirty() {
    if (!drafts.picture) return false;
    const { shape, crop } = drafts.picture;
    return crop ? Object.keys(crop).some(edge => crop[edge] !== (shape.drawing.crop?.[edge] ?? 0)) :
        pictureAlt.value !== drafts.picture.initial;
}

export function pictureCommand({ shape, crop }) {
    return crop ? { kind: 'pictureCrop', shape: shape.id, crop } :
        { kind: 'pictureAlt', shape: shape.id, text: pictureAlt.value };
}
