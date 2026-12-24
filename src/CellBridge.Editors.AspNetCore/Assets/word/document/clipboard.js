import { Fragment, Slice, TextSelection } from '../../word-engine.js';
import { canSuggest, editing } from '../access.js';
import { replaceSuggestion } from '../review/suggestions.js';
import { showNotice, showProtectedNotice } from '../save/notice.js';
import { sync } from '../session.js';
import { withoutOrigin } from './commands.js';
import { colorPattern, formatting, highlightColors, isHeading, lists, pasteFontPattern, valueMarks } from './format.js';
import { schema } from './schema.js';
import { touchesProtected } from './selection.js';
import { nextParagraphAttrs } from './serialization.js';

function plainClipboard(text) {
    const blocks = text.replace(/\r\n?/g, '\n').split('\n').map(line =>
        schema.nodes.paragraph.create(null, line ? schema.text(line) : null));
    return new Slice(Fragment.fromArray(blocks), 0, 0);
}

const plainPastes = new WeakSet();

export const clipboardProps = {
    clipboardTextParser: plainClipboard,
    transformPastedHTML: cleanClipboardHTML,
    transformPasted(slice, _, plain) {
        if (plain) plainPastes.add(slice);
        return slice;
    },
    handlePaste: pasteContent,
};
const pasteTags = new Set(['p', 'div', 'h1', 'h2', 'h3', 'blockquote', 'br', 'pre', 'b', 'strong',
    'i', 'em', 's', 'u', 'del', 'strike', 'sup', 'sub', 'ul', 'ol', 'table', 'tbody', 'tr', 'td', 'th']);
const pasteHighlights = new Map(Object.entries(highlightColors).filter(([, color]) => color)
    .map(([name, color]) => [color, name]));

function pasteColor(value) {
    // CSSOM serializes ordinary opaque RGB and hex colors as rgb(r, g, b).
    if (!value) return null;
    if (colorPattern.test(value)) return value.toLowerCase();
    if (/^[a-z]+$/i.test(value) &&
        !/^(?:inherit|initial|unset|revert|currentcolor|transparent)$/i.test(value)) {
        const sample = document.createElement('span');
        sample.hidden = true;
        sample.style.color = value;
        if (!sample.style.color) return null;
        document.body.append(sample);
        value = getComputedStyle(sample).color;
        sample.remove();
    }
    const rgb = /^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/.exec(value);
    return rgb ? '#' + rgb.slice(1).map(channel => Number(channel).toString(16).padStart(2, '0')).join('') : null;
}

function pasteTypography(node, clean) {
    const { style } = node;
    const font = (style.fontFamily || node.getAttribute('face') || '').split(',')[0].trim()
        .replace(/^(['"])(.*)\1$/, '$2');
    if (font.length <= 255 && pasteFontPattern.test(font) &&
        !/^(?:inherit|initial|unset|revert|serif|sans-serif|monospace|system-ui|cursive|fantasy)$/i.test(font)) {
        clean.dataset.pasteFont = font;
    }
    const size = /^([\d.]+)(pt|px)$/.exec(style.fontSize);
    if (size) {
        const points = Number(size[1]) * (size[2] === 'px' ? 0.75 : 1);
        if (points >= 0.5 && points <= 1638) clean.dataset.pasteSize = Math.round(points * 2) / 2;
    }
    if (node.localName === 'font') {
        if (!style.color) style.color = node.color;
        if (!style.fontSize && /^[1-7]$/.test(node.size)) {
            clean.dataset.pasteSize = [8, 10, 12, 14, 18, 24, 36][Number(node.size) - 1];
        }
    }
    const color = pasteColor(style.color);
    const highlight = pasteHighlights.get(pasteColor(style.backgroundColor) ?? (node.localName === 'mark' ? '#ffff00' : null));
    if (color) clean.dataset.pasteColor = color;
    if (highlight) clean.dataset.pasteHighlight = highlight;
    if (/^(?:bold|[6-9]00)$/.test(style.fontWeight)) clean.style.fontWeight = 'bold';
    if (style.fontStyle === 'italic') clean.style.fontStyle = 'italic';
    const decoration = style.textDecorationLine || style.textDecoration;
    clean.style.textDecorationLine = ['underline', 'line-through'].filter(line => decoration.includes(line)).join(' ');
}

function cleanClipboardHTML(html) {
    // Template contents are inert. Only recreate supported text elements, never
    // attach clipboard nodes or forward their URLs, styles or ProseMirror metadata.
    const source = document.createElement('template');
    source.innerHTML = html;
    const result = document.createElement('div');
    function copy(node, parent) {
        if (node.nodeType === Node.TEXT_NODE) {
            parent.append(node.data);
            return;
        }
        if (node.nodeType !== Node.ELEMENT_NODE || node.namespaceURI !== 'http://www.w3.org/1999/xhtml' ||
            node.matches('script, style, link, meta, base, title, iframe, object, embed, template, noscript, img, video, audio, [hidden]')) return;
        const tag = node.localName;
        const listItem = tag === 'li';
        const itemContent = (tag === 'p' || tag === 'div') && node.parentElement?.localName === 'li';
        const clean = document.createElement(listItem ? 'p' : itemContent || !pasteTags.has(tag) ? 'span' : tag);
        if (listItem) clean.dataset.list = node.parentElement?.localName === 'ol' ? 'ordered' : 'bullet';
        else if (tag === 'p' && lists.has(node.dataset.list)) clean.dataset.list = node.dataset.list;
        if (node.hasAttribute('style') || tag === 'font' || tag === 'mark') pasteTypography(node, clean);
        parent.append(clean);
        for (const child of node.childNodes) copy(child, clean);
    }
    for (const node of source.content.childNodes) copy(node, result);
    return result.innerHTML;
}

function pasteContent(editor, event, slice) {
    const html = event.clipboardData?.getData('text/html');
    if (/<(?:img|svg|picture)\b/i.test(html) && !slice.content.textBetween(0, slice.content.size).trim()) {
        if (!sync.failure) showNotice('Copy the picture itself or drop a PNG or JPEG file into the document.');
        return true;
    }
    if (editing.mode === 'suggesting') {
        const text = event.clipboardData?.getData('text/plain').replace(/\r\n?/g, '\n');
        if (canSuggest() && text) replaceSuggestion(editor, text.split('\n'));
        return true;
    }
    if (!editing.canEdit) return true;
    const { state } = editor;
    const { from, to, $from } = state.selection;
    if (touchesProtected(state.doc, from, to)) {
        showProtectedNotice();
        return true;
    }
    const plain = plainPastes.has(slice) || !html;
    const marks = withoutOrigin(state.storedMarks ?? $from.marks());
    const destination = plain ? marks : marks.filter(mark => valueMarks.includes(mark.type.name));
    const pasted = [];
    slice.content.forEach(node => {
        const content = [];
        const appendText = run => {
            if (!run.isText) return;
            const source = plain ? [] : run.marks.filter(mark => formatting.includes(mark.type.name));
            const merged = source.reduce((marks, mark) => mark.addToSet(marks), destination);
            content.push(schema.text(run.text, merged));
        };
        if (node.isTextblock) node.forEach(appendText);
        else if (node.isText) appendText(node);
        else return;
        const style = !plain && isHeading(node.attrs.style) ? node.attrs.style : null;
        const list = !plain && lists.has(node.attrs.list) ? node.attrs.list : null;
        if (node.isText && pasted.length) {
            pasted.at(-1).content = pasted.at(-1).content.append(Fragment.fromArray(content));
        } else {
            pasted.push({ content: Fragment.fromArray(content), style, list });
        }
    });
    if (!pasted.length || (pasted.length === 1 && !pasted[0].content.size)) return true;
    const tr = state.tr.deleteSelection();
    const cursor = tr.selection.$from;
    const parent = cursor.parent;
    if (!parent.isTextblock) return true;
    const style = isHeading(parent.attrs.style) ? 'normal' : parent.attrs.style;
    const structured = block => block.style || block.list;
    if (pasted.length === 1 && !structured(pasted[0])) {
        tr.insert(cursor.pos, pasted[0].content);
        tr.setSelection(TextSelection.create(tr.doc, cursor.pos + pasted[0].content.size));
        editor.dispatch(tr.scrollIntoView());
        return true;
    }
    // A heading or list item owns a whole paragraph. Keep surrounding text
    // out of it and leave the caret at the end of the pasted content.
    if (cursor.parentOffset && structured(pasted[0])) pasted.unshift({ content: Fragment.empty });
    const suffix = parent.content.cut(cursor.parentOffset);
    const separateSuffix = suffix.size && structured(pasted.at(-1));
    const last = pasted.length - 1;
    let end = cursor.before() + 1;
    const blocks = pasted.map(({ content, style: pastedStyle, list }, index) => {
        const pastedSize = content.size;
        if (index === 0) content = parent.content.cut(0, cursor.parentOffset).append(content);
        if (index === last && !separateSuffix) content = content.append(suffix);
        const attrs = index === 0 ? { ...parent.attrs } : nextParagraphAttrs(parent.attrs, style);
        if (pastedStyle || list) {
            attrs.style = pastedStyle ?? 'normal';
            attrs.list = list;
        }
        const block = schema.nodes.paragraph.create(attrs, content);
        end += index === last ? pastedSize + (last === 0 ? cursor.parentOffset : 0) : block.nodeSize;
        return block;
    });
    if (separateSuffix) blocks.push(schema.nodes.paragraph.create(nextParagraphAttrs(parent.attrs), suffix));
    tr.replaceWith(cursor.before(), cursor.after(), blocks);
    tr.setSelection(TextSelection.create(tr.doc, end));
    editor.dispatch(tr.scrollIntoView());
    return true;
}
