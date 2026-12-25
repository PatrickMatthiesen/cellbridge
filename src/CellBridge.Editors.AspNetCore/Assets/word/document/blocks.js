import { isHeading } from './format.js';

const blockTexts = new WeakMap();

export function blockText(node) {
    const cached = blockTexts.get(node);
    if (cached !== undefined) return cached;
    const layout = node.attrs.layout;
    const text = layout?.pageBreak || layout?.picture || layout?.chart ? ''
        : node.type.name === 'protected' ? node.attrs.runs.map(run => run.text).join('') : node.textContent;
    blockTexts.set(node, text);
    return text;
}

export function headingLevel(block) {
    const level = block.attrs.layout?.paragraph?.outlineLevel;
    if (Number.isInteger(level) && level >= 1 && level <= 9) return level;
    return isHeading(block.attrs.style) ? Number(block.attrs.style.at(-1)) : 0;
}

export function headingText(block) {
    return headingLevel(block) ? blockText(block).trim() : '';
}

export function paragraphText(paragraph) {
    return paragraph.runs.map(run => run.text).join('');
}
