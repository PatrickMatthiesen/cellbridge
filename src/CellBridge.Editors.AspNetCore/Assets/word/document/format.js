export const styleTags = { normal: 'p', heading1: 'h1', heading2: 'h2', heading3: 'h3', quote: 'blockquote' };
export const headingSizes = { heading1: 21, heading2: 17, heading3: 14 };
export const alignments = new Set(['left', 'center', 'right', 'justify']);
export const lists = new Set(['bullet', 'ordered']);
export const markTags = { bold: 'strong', italic: 'em', underline: 'u', strike: 's' };
export const markNames = Object.keys(markTags);
export const typography = ['font', 'size', 'color'];
export const highlightColors = {
    black: '#000000', blue: '#0000ff', cyan: '#00ffff', green: '#00ff00',
    magenta: '#ff00ff', red: '#ff0000', yellow: '#ffff00', white: '#ffffff',
    darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080',
    darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0',
    none: null,
};
export const styleMarks = [...typography, 'highlight'];
export const verticalTags = { superscript: 'sup', subscript: 'sub' };
export const valueMarks = [...styleMarks, 'verticalAlign', 'link'];
export const runFields = [...markNames, ...valueMarks];
// Clearing direct formatting keeps link targets. Pasting never imports them.
export const formatting = runFields.filter(name => name !== 'link');
export const isHeading = style => /^heading[1-3]$/.test(style);
export const colorPattern = /^#[0-9a-f]{6}$/i;
export const validSpacing = value => Number.isFinite(value) && value > 0;
export const pointSpacingRules = new Set(['exact', 'atLeast']);
export const paragraphMeasures = { beforeTwips: 'before', afterTwips: 'after', leftTwips: 'left', rightTwips: 'right' };
export const settingLocks = { beforeTwips: 1, afterTwips: 2, leftTwips: 4, rightTwips: 8, pageBreakBefore: 16, line: 32 };
const settingNames = Object.keys(settingLocks).filter(name => name !== 'line');
export const minTwips = -2147483648;
export const maxTwips = 2147483647;

export function validLineSpacing({ lineSpacing, lineRule, lineTwips }) {
    if (lineRule == null && lineTwips == null) return lineSpacing == null || validSpacing(lineSpacing);
    return lineSpacing == null && pointSpacingRules.has(lineRule) &&
        Number.isSafeInteger(lineTwips) && lineTwips > 0;
}

export function sameSpacing(a, b) {
    return (a.lineSpacing ?? null) === (b.lineSpacing ?? null) &&
        (a.lineRule ?? null) === (b.lineRule ?? null) && (a.lineTwips ?? null) === (b.lineTwips ?? null);
}

export function directSpacing({ lineSpacing, lineRule, lineTwips }) {
    if (lineSpacing != null) return { lineSpacing };
    if (pointSpacingRules.has(lineRule)) return { lineRule, lineTwips };
    return {};
}

export function validParagraphSettings(settings) {
    if (settings == null) return true;
    return typeof settings === 'object' && !Array.isArray(settings) &&
        Object.keys(paragraphMeasures).every(name => {
            const value = settings[name];
            const min = name === 'beforeTwips' || name === 'afterTwips' ? 0 : minTwips;
            return value == null || Number.isInteger(value) && value >= min && value <= maxTwips;
        }) && (settings.pageBreakBefore == null || typeof settings.pageBreakBefore === 'boolean');
}

export function directParagraphSettings(settings) {
    const values = settingNames.filter(name => settings?.[name] != null);
    return values.length ? Object.fromEntries(values.map(name => [name, settings[name]])) : null;
}

export function sameParagraphSettings(a, b) {
    return settingNames.every(name => (a?.[name] ?? null) === (b?.[name] ?? null));
}

export function paragraphGeometry({ layout, settings }) {
    const paragraph = layout?.paragraph;
    const inherited = paragraph?.inherited ?? paragraph;
    if (!paragraph && !settings) return null;
    const geometry = { ...paragraph };
    for (const [name, field] of Object.entries(paragraphMeasures)) {
        geometry[field] = settings?.[name] == null ? inherited?.[field] : settings[name] / 20;
    }
    for (const name of ['lineHeight', 'exactLineHeight', 'minimumLineHeight']) {
        geometry[name] = inherited?.[name] ?? paragraph?.[name];
    }
    return geometry;
}

export function validLink(value) {
    if (typeof value !== 'string' || value.length > 4096 || !/^https?:\/\/[^/?#]/i.test(value) ||
        /^https?:\/\/[^/?#]*@/i.test(value) || /[\s\\\p{Cc}<>"{}|^]|%(?![0-9a-f]{2})/iu.test(value)) return false;
    try {
        return Boolean(new URL(value).hostname);
    } catch {
        return false;
    }
}

export const pasteFontPattern = /^[\p{L}\p{N}][\p{L}\p{N}\p{M} ._'-]{0,254}$/u;

export function validRun(run) {
    return run && typeof run.text === 'string' &&
        (run.font == null || typeof run.font === 'string') &&
        (run.size == null || (Number.isFinite(run.size) && run.size > 0)) &&
        (run.color == null || (typeof run.color === 'string' && colorPattern.test(run.color))) &&
        (run.highlight == null || (typeof run.highlight === 'string' && Object.hasOwn(highlightColors, run.highlight))) &&
        (run.verticalAlign == null || typeof run.verticalAlign === 'string' && Object.hasOwn(verticalTags, run.verticalAlign)) &&
        (run.link == null || validLink(run.link)) &&
        (run.sourceRun == null || (Number.isSafeInteger(run.sourceRun) && run.sourceRun >= 0));
}
