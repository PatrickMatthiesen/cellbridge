import { changed } from './state.js';

export const characterFormatKeys = ['bold', 'italic', 'underline', 'strike', 'fontFamily', 'fontSize', 'characterSpacing', 'color'];
export const formatKeys = [...characterFormatKeys, 'align', 'list'];
export const distributedAlignments = ['dist', 'thaiDist'];
export const justifiedAlignments = ['just', 'justLow', ...distributedAlignments];
export const supportedAlignments = ['left', 'center', 'right', ...justifiedAlignments];
export const defaultColor = '#1D2736';

export const editableSize = value => value >= 1 && value <= 400;

export const colorHex = /^#[0-9a-f]{6}$/i;
export const tablePaintHex = /^#[0-9a-f]{6}(?:[0-9a-f]{2})?$/i;

export function trackChange(paragraph) {
    if (paragraph.text !== paragraph.saved || !paragraph.initial && formatKeys.some(key => formatChanged(paragraph, key))) changed.add(paragraph);
    else changed.delete(paragraph);
}

export function formatChanged(paragraph, key) {
    return paragraph.format[key] !== paragraph.savedFormat[key] || paragraph.forceFormat.has(key);
}

export function isMixedProperty(paragraph, key) {
    return paragraph.mixedProperties?.includes(key) ?? false;
}

export function effectiveFormat(shape, format) {
    return {
        bold: format?.bold ?? Boolean(shape.bold),
        italic: format?.italic ?? false,
        underline: format?.underline ?? false,
        strike: format?.strike ?? false,
        list: format?.list ?? 'none',
        fontFamily: format?.fontFamily ?? '',
        fontSize: format?.fontSize ?? shape.fontSize,
        characterSpacing: format?.characterSpacing ?? 0,
        color: (format?.color ?? shape.color ?? defaultColor).toUpperCase(),
        align: format?.align ?? 'left',
    };
}

export function prepareParagraph(shape, paragraph) {
    paragraph.saved = paragraph.text;
    paragraph.savedFormat = effectiveFormat(shape, paragraph.format);
    paragraph.format = { ...paragraph.savedFormat };
    paragraph.forceFormat = new Set();
}

export function prepareParagraphs(slide) {
    for (const shape of slide.shapes)
        for (const paragraph of shape.paragraphs) prepareParagraph(shape, paragraph);
    return slide;
}

export function textBoxValue(box, key) {
    if (key === 'anchor') return box.anchor ?? 't';
    if (key === 'wrap') return box.wrap !== false;
    return box[key + 'Inset'];
}

export function textSelection(field) {
    return [field.selectionStart, field.selectionEnd, field.selectionDirection];
}

export function cellTextFormat(shape, cell) {
    return effectiveFormat({ fontSize: shape.fontSize, bold: cell.bold, color: cell.textColor }, cell.format);
}
