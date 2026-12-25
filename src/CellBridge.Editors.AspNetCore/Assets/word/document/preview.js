import { chartDOM } from '../../word-charts.js';
import { paragraphBreakBefore, paragraphStyle } from '../../word-layout.js';
import { editablePictureDOM, tableDOM } from '../../word-tables.js';
import { editing, objectEditsAvailable } from '../access.js';
import { reviewTitle } from '../review/labels.js';
import { blockText } from './blocks.js';
import {
    highlightColors, markNames, markTags, paragraphGeometry, styleMarks, styleTags, verticalTags,
} from './format.js';
import { model } from './sources.js';

export const referenceTitles = { entry: 'Edit contents entry', caption: 'Edit figure caption' };

export function runStyle(name, value) {
    if (name === 'font') return `font-family:${JSON.stringify(value)}`;
    if (name === 'size') return `font-size:${value}pt`;
    if (name === 'highlight') return highlightColors[value] ? `background-color:${highlightColors[value]}` : null;
    return `color:${value}`;
}

export function blockDOM(attrs) {
    const { style, align, list, lineSpacing, lineRule, lineTwips, layout } = attrs;
    const paragraph = paragraphGeometry(attrs);
    const height = lineTwips === null ? lineSpacing : `${lineTwips / 20}pt`;
    const minimum = lineRule === 'atLeast' ? lineTwips / 20
        : height === null ? paragraph?.minimumLineHeight : null;
    return [list ? 'p' : styleTags[style], {
        id: Number.isSafeInteger(layout?.bookmark) ? 'word-bookmark-' + layout.bookmark : null,
        'data-align': align, 'data-list': list,
        style: [paragraphStyle(paragraph), height === null ? null : `line-height:${height}`,
            minimum != null ? `--word-minimum-line-height:${minimum}pt` : null]
            .filter(Boolean).join(';') || null,
        'data-typed': layout?.paragraph?.size ? '' : null,
        'data-native-style': layout?.paragraph?.styleId ?? null,
        'data-minimum-spacing': minimum != null ? '' : null,
        'data-page-start': paragraphBreakBefore(attrs) ? '' : null,
    }];
}

export function noteLabel(note) {
    const name = note.kind === 'endnote' ? 'Endnote' : 'Footnote';
    return note.number == null ? name : name + ' ' + note.number;
}

function noteAttributes(note, key) {
    const label = noteLabel(note);
    if (!objectEditsAvailable() || note.canEdit !== true || !Number.isSafeInteger(note.id)) return { 'aria-label': label };
    return {
        'aria-label': label, title: 'Edit ' + label.toLowerCase(), tabindex: '0', 'aria-keyshortcuts': 'Enter Space',
        'data-word-note': note.kind, 'data-note-id': note.id, 'data-note-key': key,
    };
}

export function noteMarker(note, key) {
    const attrs = noteAttributes(note, key);
    if (attrs.tabindex) attrs.role = 'button';
    return ['sup', attrs, String(note.number ?? '*')];
}

export function noteBody(note, key) {
    const prefix = note.kind === 'endnote' ? 'Endnote ' : '';
    return ['span', { class: 'word-footnote', role: 'note', ...noteAttributes(note, key) },
        prefix + (note.number == null ? '* ' : note.number + '. ') + note.text];
}

export function protectedDOM(node, matches = []) {
    const [tag, attrs] = blockDOM(node.attrs);
    const items = model.reviewsBySource.get(model.sourceByKey.get(node.attrs.key));
    const annotated = items && editing.mode !== 'viewing';
    const reason = node.attrs.reason;
    const details = items ? { 'data-reviewed': '', title: annotated ? 'Review changes and comments' : null }
        : reason ? { 'data-unsupported': '', title: reason }
        : { 'data-protected': '', title: 'This paragraph is protected.' };
    if (items?.some(item => item.kind === 'paragraphDelete')) details['data-deleted-break'] = '';
    const layout = node.attrs.layout;
    if (layout && !items) {
        const locked = { ...details, contenteditable: 'false', tabindex: '0' };
        const editable = objectEditsAvailable();
        if (layout.table) return ['div', { ...locked, class: 'word-table-wrap' }, tableDOM(layout.table, matches, editable)];
        if (layout.chart) return ['div', { ...attrs, ...locked }, chartDOM(layout.chart)];
        if (layout.picture) return ['div', {
            ...attrs, ...locked, 'data-align': layout.picture.alignment ?? layout.picture.align,
            title: editable && layout.picture.canEdit === true ? 'Picture properties' : locked.title,
            tabindex: editable && layout.picture.canEdit === true ? null : locked.tabindex,
        }, editablePictureDOM(layout.picture, editable)];
        if (layout.pageBreak) return ['div', { ...locked, 'data-page-start': '', class: 'word-break' }];
    }
    // Split at both search and review boundaries. Deletions and paragraph marks
    // have no extent in the final text, so insert them without advancing offset.
    const points = new Map();
    function point(offset) {
        if (!points.has(offset)) points.set(offset, { markers: [], starts: [], ends: [] });
        return points.get(offset);
    }
    function range(start, end, attrs) {
        if (start >= end) return;
        point(start).starts.push(attrs);
        point(end).ends.push(attrs);
    }
    for (const match of matches) range(match.offset, match.end, { class: match.className });
    if (annotated) for (const item of items) {
        if (item.parentId != null) continue;
        const { id, kind, start, length, text } = item;
        const deleted = kind === 'delete' || kind === 'paragraphDelete';
        const mark = kind ? {
            'data-revision-id': id, class: deleted ? 'revision-delete' : 'revision-insert',
        } : { 'data-comment-id': id, class: item.resolved ? 'comment-anchor resolved' : 'comment-anchor' };
        mark.title = reviewTitle(item);
        if (kind === 'paragraphInsert' || kind === 'paragraphDelete' || deleted || !length) {
            const label = kind === 'delete' || kind === 'insert' ? text : kind ? '¶' : '※';
            if (kind === 'paragraphInsert' || kind === 'paragraphDelete' || !kind) mark.class += ' review-symbol';
            point(start).markers.push(['span', mark, label]);
        } else range(start, start + length, mark);
    }
    const footnotes = items ? [] : layout?.footnotes ?? [];
    for (const note of footnotes) {
        point(note.offset).markers.push(noteMarker(note, node.attrs.key));
    }
    const link = items ? null : layout?.bookmarkLink;
    const hasLink = Number.isSafeInteger(link) && link >= 0;
    const reference = hasLink && layout?.paragraph?.dotLeader > 0 ? blockText(node) : '';
    const tab = /^[^\t\r\n]+\t\d+$/.test(reference) ? reference.indexOf('\t') : -1;
    if (tab >= 0) {
        point(tab);
        point(tab + 1);
    }
    const boundaries = [...points.keys()].sort((a, b) => a - b);
    const active = new Set();
    const children = [];
    let offset = 0;
    let index = 0;
    let separator;
    function boundary() {
        const { starts, ends, markers } = points.get(boundaries[index++]);
        for (const mark of ends) active.delete(mark);
        for (const mark of starts) active.add(mark);
        children.push(...markers);
    }
    for (const run of node.attrs.runs) {
        const end = offset + run.text.length;
        const css = styleMarks.filter(name => run[name] != null)
            .map(name => runStyle(name, run[name])).filter(Boolean).join(';');
        const base = offset;
        while (offset < end) {
            if (boundaries[index] === offset) boundary();
            const to = Math.min(end, boundaries[index] ?? end);
            const text = run.text.slice(offset - base, to - base);
            let child = markNames.reduceRight((child, name) =>
                run[name] ? [markTags[name], child] : child, text);
            if (run.verticalAlign) child = [verticalTags[run.verticalAlign], child];
            if (css) child = ['span', { style: css }, child];
            if (run.link) child = ['span', { class: 'word-link', title: run.link }, child];
            // Overlapping threads share a highlight. Keep every thread in the panel
            // without nesting a DOM element for each comment on the same phrase.
            let highlighted = false;
            for (const mark of active) {
                if (mark['data-comment-id'] != null) {
                    if (highlighted) continue;
                    highlighted = true;
                }
                child = ['span', mark, child];
            }
            if (offset === tab) separator = children.length;
            children.push(child);
            offset = to;
        }
    }
    if (boundaries[index] === offset) boundary();
    if (hasLink) {
        const anchor = { href: '#word-bookmark-' + link, 'data-word-link': String(link) };
        // Keep the original tab and the saved page number in the text, including any search highlights.
        if (separator !== undefined) {
            anchor.class = 'word-contents-link';
            children.splice(0, children.length, ['span', ...children.slice(0, separator)],
                ['span', { class: 'word-contents-tab' }, children[separator]], ['span', ...children.slice(separator + 1)]);
        }
        children.splice(0, children.length, ['a', anchor, ...children]);
    }
    for (const note of footnotes) {
        children.push(noteBody(note, node.attrs.key));
    }
    if (items) details.id = null;
    const kind = layout?.reference?.kind;
    if (!items && Object.hasOwn(referenceTitles, kind) && objectEditsAvailable()) {
        const title = referenceTitles[kind];
        details.title = title;
        details['data-word-reference'] = kind;
        if (kind === 'caption') details['aria-keyshortcuts'] = 'Enter Space';
        else {
            // A separate control keeps the link and its native keyboard activation intact.
            children.push(['button', { type: 'button', class: 'word-edit-reference', title,
                'aria-label': title, 'aria-haspopup': 'dialog', 'aria-controls': 'object-dialog' }]);
        }
    }
    return [tag, {
        ...attrs, ...details, contenteditable: 'false', tabindex: items && !annotated ? null : '0',
    }, ...children];
}
