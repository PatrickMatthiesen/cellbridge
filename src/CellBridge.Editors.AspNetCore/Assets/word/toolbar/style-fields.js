import { paragraphStyle } from '../../word-layout.js';
import { drafts } from '../access.js';
import { byId, objects, styleFields } from '../controls.js';
import { pointSpacingRules } from '../document/format.js';
import { validAlignment } from '../document/schema.js';

export const styleInputs = Object.fromEntries([...styleFields.querySelectorAll('input, select')].map(input => [input.name, input]));
export const borderSides = ['left', 'bottom'];

export function styleValues() {
    return Object.fromEntries(Object.entries(styleInputs).map(([field, input]) => [field,
        input.type === 'checkbox' ? input.checked : input.type === 'number' && input.value ? input.valueAsNumber : input.value]));
}

export function styleChanges(initial, values) {
    const properties = {};
    if (values.outlineLevel !== initial.outlineLevel) properties.outlineLevel = Number(values.outlineLevel);
    for (const field of ['font', 'size', 'color', 'bold', 'italic', 'align', 'keepNext', 'keepLines', 'pageBreakBefore']) {
        if (values[field] !== initial[field]) properties[field] = values[field];
    }
    for (const field of ['before', 'after']) {
        if (values[field] !== initial[field]) properties[field + 'Twips'] = Math.round(values[field] * 20);
    }
    if (initial.lineRule !== values.lineRule || values.lineRule !== 'inherit' && initial.line !== values.line) {
        if (values.lineRule === 'multiple') properties.lineSpacing = values.line;
        else {
            properties.lineRule = values.lineRule;
            if (pointSpacingRules.has(values.lineRule)) properties.lineTwips = Math.round(values.line * 20);
        }
    }
    if (initial.shaded !== values.shaded || values.shaded && initial.fill !== values.fill) {
        properties.fill = values.shaded ? values.fill : 'none';
    }
    for (const side of borderSides) {
        const width = values[side + 'Width'];
        if (initial[side + 'Width'] !== width || width && ['Color', 'Space'].some(key => initial[side + key] !== values[side + key])) {
            properties[side + 'Border'] = width ? { width, color: values[side + 'Color'], space: values[side + 'Space'] }
                : { width: 0 };
        }
    }
    return properties;
}

export function validateStyleChanges(initial, values) {
    for (const [field, input] of Object.entries(styleInputs)) {
        const unchanged = initial[field] === values[field] && (field !== 'line' || initial.lineRule === values.lineRule);
        if (input.disabled || unchanged) continue;
        const empty = !input.value.trim() && (field === 'font' || input.type === 'number');
        const thin = field.endsWith('Width') && values[field] > 0 && values[field] < 0.25;
        if (!empty && !thin && input.checkValidity()) continue;
        const section = input.closest('details');
        if (section) section.open = true;
        objects.error.textContent = thin ? 'Use 0 or a width of at least 0.25 pt.'
            : empty ? 'Enter a value for this setting.' : input.validationMessage;
        input.focus();
        return false;
    }
    return true;
}

export function stylePreview(element, paragraph, align) {
    const { font, size, bold, italic, color, fill, leftBorder, bottom } = paragraph ?? {};
    element.style.cssText = paragraphStyle({ font, bold, italic, color, fill,
        leftBorder: leftBorder && { ...leftBorder, space: 3 }, bottom: bottom && { ...bottom, space: 1 } });
    element.style.setProperty('--sample-size', (size || 11) + 'pt');
    element.style.textAlign = validAlignment(align);
}

export function updateStyleFields(target) {
    const { lineRule, line, shaded, fill } = styleInputs;
    const points = pointSpacingRules.has(lineRule.value);
    const original = drafts.object.initial;
    if (target === lineRule) {
        line.value = original.lineRule === lineRule.value ? original.line : points ? 12 : 1;
    }
    byId('word-style-line-label').textContent = points ? 'Height (pt)' : 'Lines';
    line.disabled = lineRule.value === 'inherit';
    line.min = points ? '0.05' : String(1 / 240);
    line.max = points ? '1584' : '132';
    line.step = points ? '0.05' : 'any';
    fill.disabled = !shaded.checked;
    const values = styleValues();
    const paragraph = { ...values, fill: values.shaded ? values.fill : null };
    for (const side of borderSides) {
        const width = values[side + 'Width'];
        styleInputs[side + 'Space'].disabled = styleInputs[side + 'Color'].disabled = !width;
        if (width) paragraph[side === 'left' ? 'leftBorder' : 'bottom'] = {
            width: Math.min(width, 12), color: values[side + 'Color'],
        };
    }
    stylePreview(byId('word-style-preview'), paragraph, values.align);
}
