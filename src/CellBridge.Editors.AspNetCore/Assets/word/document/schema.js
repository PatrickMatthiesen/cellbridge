import { Schema } from '../../word-engine.js';
import { blockText } from './blocks.js';
import {
    alignments, colorPattern, highlightColors, lists, markTags, pasteFontPattern, styleMarks, styleTags,
    verticalTags,
} from './format.js';
import { blockDOM, protectedDOM, runStyle } from './preview.js';

export const schema = new Schema({
    nodes: {
        doc: { content: '(paragraph | protected)+' },
        paragraph: {
            attrs: {
                key: { default: null }, style: { default: 'normal' }, align: { default: 'left' },
                list: { default: null }, notes: { default: null },
                layout: { default: null }, lineSpacing: { default: null }, lineRule: { default: null }, lineTwips: { default: null },
                settings: { default: null }, settingLocks: { default: 0 }, splitFromKey: { default: null },
            },
            whitespace: 'pre',
            content: 'text*',
            parseDOM: Object.entries(styleTags).map(([style, tag]) => ({
                tag,
                getAttrs: node => ({
                    style, align: validAlignment(node.dataset.align),
                    list: lists.has(node.dataset.list) ? node.dataset.list : null,
                }),
            })),
            toDOM: node => [...blockDOM(node.attrs), 0],
        },
        protected: {
            attrs: {
                key: {}, style: {}, align: {}, runs: {}, list: { default: null },
                layout: { default: null }, lineSpacing: { default: null }, lineRule: { default: null }, lineTwips: { default: null },
                settings: { default: null }, settingLocks: { default: 0 },
                reason: { default: null },
            },
            selectable: false,
            leafText: blockText,
            toDOM: node => protectedDOM(node),
        },
        text: {},
    },
    marks: {
        // Keep document links inert. Only the panel can open a validated destination.
        link: {
            attrs: { value: {} },
            inclusive: false,
            toDOM: mark => ['span', { class: 'word-link', title: mark.attrs.value }, 0],
        },
        ...Object.fromEntries(Object.entries(markTags).map(([name, tag]) => [name, {
            parseDOM: [{ tag }, ...({
                bold: [{ tag: 'b' }, { style: 'font-weight', getAttrs: value => /^(?:bold|[6-9]00)$/.test(value) && null }],
                italic: [{ tag: 'i' }, { style: 'font-style=italic' }],
                underline: [{ style: 'text-decoration', consuming: false, getAttrs: value => /\bunderline\b/.test(value) && null },
                    { style: 'text-decoration-line', consuming: false, getAttrs: value => /\bunderline\b/.test(value) && null }],
                strike: [{ tag: 'del' }, { tag: 'strike' },
                    { style: 'text-decoration', getAttrs: value => /\bline-through\b/.test(value) && null },
                    { style: 'text-decoration-line', getAttrs: value => /\bline-through\b/.test(value) && null }],
            }[name] ?? [])],
            toDOM: () => [tag, 0],
        }])),
        ...Object.fromEntries(styleMarks.map(name => [name, {
            attrs: { value: {} },
            parseDOM: [{
                tag: `[data-paste-${name}]`, consuming: false, priority: 60,
                getAttrs: node => {
                    const value = node.getAttribute('data-paste-' + name);
                    if (name === 'size') return Number(value) >= 0.5 && Number(value) <= 1638 ? { value: Number(value) } : false;
                    if (name === 'font' && !pasteFontPattern.test(value) ||
                        name === 'color' && !colorPattern.test(value) ||
                        name === 'highlight' && !Object.hasOwn(highlightColors, value)) return false;
                    return { value };
                },
            }],
            toDOM: mark => ['span', { style: runStyle(name, mark.attrs.value) }, 0],
        }])),
        verticalAlign: {
            attrs: { value: {} },
            parseDOM: Object.entries(verticalTags).map(([value, tag]) => ({ tag, attrs: { value } })),
            toDOM: mark => [verticalTags[mark.attrs.value], 0],
        },
        origin: { attrs: { key: {}, id: {}, previous: { default: null } }, toDOM: () => ['span', 0] },
    },
});

export function validAlignment(value) {
    return alignments.has(value) ? value : 'left';
}
