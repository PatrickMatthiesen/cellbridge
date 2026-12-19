import { chartDOM } from './word-charts.js';
import { paragraphStyle, setPageSize, pagePlugin, retainTableBreaks } from './word-layout.js';
import { editablePictureDOM, tableDOM, tableLayouts } from './word-tables.js';
import {
    baseKeymap, closeHistory, Decoration, DecorationSet, DOMSerializer, EditorState, EditorView, Fragment,
    history, keymap, Plugin, PluginKey, redo, redoDepth, Schema, Selection, Slice, TextSelection,
    toggleMark, undo, undoDepth,
} from './word-engine.js';

const MAX_REQUEST_BYTES = 2 * 1024 * 1024;
const requestEncoder = new TextEncoder();
const styleTags = { normal: 'p', heading1: 'h1', heading2: 'h2', heading3: 'h3', quote: 'blockquote' };
const headingSizes = { heading1: 21, heading2: 17, heading3: 14 };
const alignments = new Set(['left', 'center', 'right', 'justify']);
const lists = new Set(['bullet', 'ordered']);
const markTags = { bold: 'strong', italic: 'em', underline: 'u', strike: 's' };
const markNames = Object.keys(markTags);
const typography = ['font', 'size', 'color'];
const highlightColors = {
    black: '#000000', blue: '#0000ff', cyan: '#00ffff', green: '#00ff00',
    magenta: '#ff00ff', red: '#ff0000', yellow: '#ffff00', white: '#ffffff',
    darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080',
    darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0',
    none: null,
};
const valueMarks = [...typography, 'highlight'];
const formatting = [...markNames, ...valueMarks];
const isHeading = style => /^heading[1-3]$/.test(style);
const colorPattern = /^#[0-9a-f]{6}$/i;
const validSpacing = value => Number.isFinite(value) && value > 0;
const pointSpacingRules = new Set(['exact', 'atLeast']);

function validLineSpacing({ lineSpacing, lineRule, lineTwips }) {
    if (lineRule == null && lineTwips == null) return lineSpacing == null || validSpacing(lineSpacing);
    return lineSpacing == null && pointSpacingRules.has(lineRule) &&
        Number.isSafeInteger(lineTwips) && lineTwips > 0;
}

function sameSpacing(a, b) {
    return (a.lineSpacing ?? null) === (b.lineSpacing ?? null) &&
        (a.lineRule ?? null) === (b.lineRule ?? null) && (a.lineTwips ?? null) === (b.lineTwips ?? null);
}

function directSpacing({ lineSpacing, lineRule, lineTwips }) {
    if (lineSpacing != null) return { lineSpacing };
    if (pointSpacingRules.has(lineRule)) return { lineRule, lineTwips };
    return {};
}

function runStyle(name, value) {
    if (name === 'font') return `font-family:${JSON.stringify(value)}`;
    if (name === 'size') return `font-size:${value}pt`;
    if (name === 'highlight') return highlightColors[value] ? `background-color:${highlightColors[value]}` : null;
    return `color:${value}`;
}

function blockDOM({ style, align, list, lineSpacing, lineTwips, layout }) {
    const height = lineTwips === null ? lineSpacing : `${lineTwips / 20}pt`;
    return [list ? 'p' : styleTags[style], {
        'data-align': align, 'data-list': list,
        style: [paragraphStyle(layout?.paragraph), height === null ? null : `line-height:${height}`]
            .filter(Boolean).join(';') || null,
        'data-typed': layout?.paragraph?.size ? '' : null,
        'data-page-start': layout?.paragraph?.breakBefore ? '' : null,
    }];
}

function protectedDOM(node, matches = []) {
    const [tag, attrs] = blockDOM(node.attrs);
    const items = reviewsBySource.get(sourceByKey.get(node.attrs.key));
    const annotated = items && mode !== 'viewing';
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
            ...attrs, ...locked, 'data-align': layout.picture.align,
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
        point(note.offset).markers.push(['sup', { 'aria-label': 'Footnote ' + note.number }, String(note.number)]);
    }
    const boundaries = [...points.keys()].sort((a, b) => a - b);
    const active = new Set();
    const children = [];
    let offset = 0;
    let index = 0;
    function boundary() {
        const { starts, ends, markers } = points.get(boundaries[index++]);
        for (const mark of ends) active.delete(mark);
        for (const mark of starts) active.add(mark);
        children.push(...markers);
    }
    for (const run of node.attrs.runs) {
        const end = offset + run.text.length;
        const css = valueMarks.filter(name => run[name] != null)
            .map(name => runStyle(name, run[name])).filter(Boolean).join(';');
        const base = offset;
        while (offset < end) {
            if (boundaries[index] === offset) boundary();
            const to = Math.min(end, boundaries[index] ?? end);
            const text = run.text.slice(offset - base, to - base);
            let child = markNames.reduceRight((child, name) =>
                run[name] ? [markTags[name], child] : child, text);
            if (css) child = ['span', { style: css }, child];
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
            children.push(child);
            offset = to;
        }
    }
    if (boundaries[index] === offset) boundary();
    const link = items ? null : layout?.bookmarkLink;
    if (Number.isSafeInteger(link) && link >= 0) {
        children.splice(0, children.length, ['a', { href: '#word-bookmark-' + link, 'data-word-link': String(link) }, ...children]);
    }
    for (const note of footnotes) {
        children.push(['span', { class: 'word-footnote', role: 'note', 'aria-label': 'Footnote ' + note.number },
            note.number + '. ' + note.text]);
    }
    const bookmark = items ? null : layout?.bookmark;
    if (Number.isSafeInteger(bookmark) && bookmark >= 0) {
        details.id = 'word-bookmark-' + bookmark;
    }
    return [tag, {
        ...attrs, ...details, contenteditable: 'false', tabindex: items && !annotated ? null : '0',
    }, ...children];
}

const schema = new Schema({
    nodes: {
        doc: { content: '(paragraph | protected)+' },
        paragraph: {
            attrs: {
                key: { default: null }, style: { default: 'normal' }, align: { default: 'left' },
                list: { default: null },
                layout: { default: null }, lineSpacing: { default: null }, lineRule: { default: null }, lineTwips: { default: null },
            },
            whitespace: 'pre',
            content: 'text*',
            parseDOM: Object.entries(styleTags).map(([style, tag]) => ({
                tag,
                getAttrs: node => ({ style, align: validAlignment(node.dataset.align) }),
            })),
            toDOM: node => [...blockDOM(node.attrs), 0],
        },
        protected: {
            attrs: {
                key: {}, style: {}, align: {}, runs: {}, list: { default: null },
                layout: { default: null }, lineSpacing: { default: null }, lineRule: { default: null }, lineTwips: { default: null },
                reason: { default: null },
            },
            selectable: false,
            leafText: blockText,
            toDOM: node => protectedDOM(node),
        },
        text: {},
    },
    marks: {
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
        ...Object.fromEntries(valueMarks.map(name => [name, {
            attrs: { value: {} },
            toDOM: mark => ['span', { style: runStyle(name, mark.attrs.value) }, 0],
        }])),
        origin: { attrs: { key: {}, id: {}, previous: { default: null } }, toDOM: () => ['span', 0] },
    },
});

const byId = id => document.getElementById(id);
const controls = {
    name: byId('document-name'), status: byId('save-status'), save: byId('save'), tools: byId('tools'),
    undo: byId('undo'), redo: byId('redo'), style: byId('paragraph-style'),
    font: byId('font-family'), size: byId('font-size'), color: byId('text-color'),
    highlight: byId('text-highlight'), spacing: byId('line-spacing'),
    clear: byId('clear-format'), bullet: byId('bullet-list'), ordered: byId('ordered-list'),
    findToggle: byId('find-toggle'), findPanel: byId('find-panel'), findText: byId('find-text'),
    replaceText: byId('replace-text'), findPrev: byId('find-prev'), findNext: byId('find-next'),
    replaceOne: byId('replace-one'), replaceAll: byId('replace-all'), findClose: byId('find-close'),
    findCount: byId('find-count'),
    marks: [...document.querySelectorAll('.tools [data-mark]')],
    alignments: [...document.querySelectorAll('.tools [data-align]')],
    loading: byId('loading-message'), workspace: byId('workspace'), editor: byId('editor'),
    outline: byId('outline'), outlineItems: byId('outline-items'), outlineEmpty: byId('outline-empty'),
    protectedNote: byId('protected-note'), wordCount: byId('word-count'),
    notice: byId('notice'), noticeText: byId('notice-text'), retry: byId('retry'), copy: byId('copy-text'),
};
const api = document.body.dataset.apiUrl;
const segmenter = typeof Intl.Segmenter === 'function' ? new Intl.Segmenter(undefined, { granularity: 'word' }) : null;
const wordCounts = new WeakMap();
const blockTexts = new WeakMap();
let nextKey = 0;
let nextOrigin = 0;
// Node keys stay stable in undo history. Word source indexes change after each save.
let sourceByKey = new Map();
let sourceRuns = new Map();
let view;
let baseline;
let savedRevision;
let canEdit = false;
let allowEditing = false;
let canReview = false;
let mode;
let reviewsBySource = new Map();
let reviewRevisions = [];
let reviewCards = new Map();
let currentReviewItem;
let draft;
let reviewing = false;
const review = {
    mode: byId('review-mode'), toggle: byId('review-toggle'), count: byId('review-count'),
    panel: byId('review-panel'), close: byId('review-close'), items: byId('review-items'),
    previous: byId('review-previous'), next: byId('review-next'), position: byId('review-position'),
    comment: byId('add-comment'), form: byId('review-form'), input: byId('review-text'),
    submit: byId('review-submit'), cancel: byId('review-cancel'), status: byId('review-status'),
};
const suggestion = {
    actions: byId('suggest-actions'), submit: byId('suggest-submit'), cancel: byId('suggest-cancel'),
};
const objects = {
    dialog: byId('object-dialog'), form: byId('object-form'), title: byId('object-title'),
    textFields: byId('object-text-fields'), text: byId('object-text'), pictureFields: byId('object-picture-fields'),
    width: byId('object-width'), height: byId('object-height'), lock: byId('object-lock'), alt: byId('object-alt'),
    error: byId('object-error'), progress: byId('object-progress'), status: byId('object-edit-status'),
    apply: byId('object-apply'), cancel: byId('object-cancel'),
};
const authoring = {
    insertTable: byId('word-insert-table'), insertPicture: byId('word-insert-picture'),
    layout: byId('word-table-layout'), cellLayout: byId('word-object-table-layout'),
    tableFields: byId('word-table-fields'), context: byId('word-table-context'),
    actionField: byId('word-table-action-field'), action: byId('word-table-action'),
    grid: byId('word-table-grid'), rows: byId('word-table-rows'), columns: byId('word-table-columns'),
    sizeField: byId('word-table-size-field'), sizeLabel: byId('word-table-size-label'), size: byId('word-table-size'),
    colorField: byId('word-table-color-field'), colorLabel: byId('word-table-color-label'), color: byId('word-table-color'),
    help: byId('word-table-action-help'), uploadFields: byId('word-upload-fields'), file: byId('word-picture-file'),
    preview: byId('word-picture-preview'), image: byId('word-picture-image'),
    pictureSize: byId('word-picture-size'), alt: byId('word-picture-alt'),
};
let selectedTableCell;
let objectDraft;
let loading = false;
let saving = false;
let reconciling = false;
let autosaved = false;
let saveFailure;
let headings = [];
let currentHeading;
let documentDetails;
let dirtyBaseline;
let dirtySnapshots = new WeakMap();
let nativeFormattingTargetProtected = false;
const session = window.CellBridgeSession({ dirty, save });

function validAlignment(value) {
    return alignments.has(value) ? value : 'left';
}

function blockText(node) {
    const cached = blockTexts.get(node);
    if (cached !== undefined) return cached;
    const layout = node.attrs.layout;
    const text = layout?.pageBreak || layout?.picture || layout?.chart ? ''
        : node.type === schema.nodes.protected ? node.attrs.runs.map(run => run.text).join('') : node.textContent;
    blockTexts.set(node, text);
    return text;
}

function nextParagraphAttrs(attrs, style = attrs.style) {
    return { ...attrs, key: ++nextKey, style, layout: null };
}

function originMark(key, previous = null) {
    return schema.marks.origin.create({ key, id: ++nextOrigin, previous });
}

function runMarks(run) {
    return [
        ...markNames.filter(name => run[name] === true).map(name => schema.marks[name].create()),
        ...valueMarks.filter(name => run[name] != null)
            .map(name => schema.marks[name].create({ value: run[name] })),
    ];
}

function runFormat(marks) {
    return Object.fromEntries(formatting.map(name => {
        const mark = schema.marks[name].isInSet(marks);
        return [name, markNames.includes(name) ? Boolean(mark) : mark?.attrs.value ?? null];
    }));
}

function sourceRunFor(marks, key) {
    let origin = schema.marks.origin.isInSet(marks)?.attrs;
    // A formatting split inherits its original Word run until the new run has been saved.
    while (origin && origin.key === key) {
        if (sourceRuns.has(origin.id)) return sourceRuns.get(origin.id);
        origin = origin.previous;
    }
    return null;
}

function validRun(run) {
    return run && typeof run.text === 'string' &&
        (run.font == null || typeof run.font === 'string') &&
        (run.size == null || (Number.isFinite(run.size) && run.size > 0)) &&
        (run.color == null || (typeof run.color === 'string' && colorPattern.test(run.color))) &&
        (run.highlight == null || (typeof run.highlight === 'string' && Object.hasOwn(highlightColors, run.highlight))) &&
        (run.sourceRun == null || (Number.isSafeInteger(run.sourceRun) && run.sourceRun >= 0));
}

function parseResponse(data) {
    if (!data || typeof data.name !== 'string' || typeof data.canEdit !== 'boolean' ||
        typeof data.csrfToken !== 'string' || (typeof data.version !== 'string' && !Number.isSafeInteger(data.version)) ||
        (data.presenceScope != null && typeof data.presenceScope !== 'string') ||
        !Array.isArray(data.paragraphs)) {
        throw new Error('The server returned an invalid document.');
    }
    let lastSource = -1;
    for (const paragraph of data.paragraphs) {
        if (!paragraph || !Object.hasOwn(styleTags, paragraph.style) || !alignments.has(paragraph.align) ||
            typeof paragraph.readOnly !== 'boolean' || !Array.isArray(paragraph.runs) ||
            paragraph.runs.some(run => !validRun(run)) ||
            (paragraph.list != null && !lists.has(paragraph.list)) ||
            !validLineSpacing(paragraph) ||
            (paragraph.readOnlyReason != null && typeof paragraph.readOnlyReason !== 'string') ||
            (paragraph.source !== null && (!Number.isSafeInteger(paragraph.source) || paragraph.source <= lastSource))) {
            throw new Error('The server returned an invalid document block.');
        }
        if (paragraph.source !== null) lastSource = paragraph.source;
    }
    for (const list of [data.revisions ?? [], data.comments ?? []]) {
        if (!Array.isArray(list) || list.some(item => !item || typeof item.id !== 'string' ||
            !Number.isSafeInteger(item.source) || !Number.isSafeInteger(item.start) || item.start < 0 ||
            !Number.isSafeInteger(item.length) || item.length < 0 || typeof item.text !== 'string')) {
            throw new Error('The server returned invalid review details.');
        }
    }
    return data;
}

function makeDocument(paragraphs, layout = savedRevision.layout) {
    const nodes = paragraphs.map(paragraph => {
        const { source, style, align, runs, readOnly, list = null, readOnlyReason = null } = paragraph;
        const key = ++nextKey;
        const attrs = { key, style, align, list, layout: layout?.blocks[source] ?? null, ...directSpacing(paragraph) };
        if (source !== null) sourceByKey.set(key, source);
        if (readOnly) return schema.nodes.protected.create({ ...attrs, runs, reason: readOnlyReason });
        const content = runs.filter(run => run.text.length).map(run => {
            const origin = originMark(key);
            if (source !== null && run.sourceRun != null) {
                sourceRuns.set(origin.attrs.id, run.sourceRun);
            }
            return schema.text(run.text, [...runMarks(run), origin]);
        });
        return schema.nodes.paragraph.create(attrs, content);
    });
    if (!nodes.length) {
        nodes.push(schema.nodes.paragraph.create({ key: ++nextKey }));
    }
    return schema.nodes.doc.create(null, nodes);
}

function serialize(doc) {
    const savedBySource = new Map(savedRevision.paragraphs.map(paragraph => [paragraph.source, paragraph]));
    const paragraphs = [];
    doc.forEach(block => {
        const { key, style, align, list } = block.attrs;
        const source = sourceByKey.get(key) ?? null;
        const saved = source === null ? undefined : savedBySource.get(source);
        const spacing = directSpacing(block.attrs);
        if (block.type === schema.nodes.protected) {
            paragraphs.push(saved ?? {
                source, style, align, list, runs: block.attrs.runs, readOnly: true,
                readOnlyReason: block.attrs.reason, ...spacing,
            });
            return;
        }
        const savedHighlights = new Map(saved?.runs.map(run => [run.sourceRun, run.highlight]));
        const runs = [];
        block.forEach(run => {
            const sourceRun = sourceRunFor(run.marks, key);
            const { highlight, ...format } = runFormat(run.marks);
            const entry = { text: run.text, ...format, sourceRun };
            const savedHighlight = savedHighlights.get(sourceRun);
            // Undo can remove a direct highlight after it has already been saved.
            if (highlight !== null) entry.highlight = highlight;
            else if (sourceRun !== null && savedHighlight != null) entry.highlight = 'inherit';
            runs.push(entry);
        });
        // Omitting spacing preserves the saved value. Undo can restore style inheritance.
        if (saved && !sameSpacing(block.attrs, saved) && block.attrs.lineSpacing === null &&
            block.attrs.lineRule === null) spacing.lineRule = 'inherit';
        paragraphs.push({ source, style, align, runs, readOnly: false, list, readOnlyReason: null, ...spacing });
    });
    return paragraphs;
}

function touchesProtected(doc, from, to) {
    let protectedBlock = false;
    doc.nodesBetween(from, to, node => {
        if (node.type === schema.nodes.protected) protectedBlock = true;
        return false;
    });
    return protectedBlock;
}

function protectedPreview(node) {
    const element = node?.nodeType === Node.ELEMENT_NODE ? node : node?.parentElement;
    const preview = element?.closest('[contenteditable="false"]');
    return preview && preview.parentNode === view.dom ? preview : null;
}

function nativeFormattingTargetIsProtected() {
    const native = document.getSelection();
    return Boolean(protectedPreview(document.activeElement) ||
        protectedPreview(native?.anchorNode) || protectedPreview(native?.focusNode));
}

function protectedFormattingTarget(state) {
    return nativeFormattingTargetIsProtected() ||
        touchesProtected(state.doc, state.selection.from, state.selection.to);
}

const inlineEdits = new WeakMap();

function inlineEdit(tr) {
    if (inlineEdits.has(tr)) return inlineEdits.get(tr);
    const edit = singleParagraphReplacement(tr);
    inlineEdits.set(tr, edit);
    return edit;
}

function singleParagraphReplacement(tr) {
    if (tr.steps.length !== 1) return null;
    const [step] = tr.steps;
    // The bundled ProseMirror engine registers ReplaceStep under this JSON ID.
    // A closed text slice inside one paragraph cannot change any block boundary or key.
    if (step.jsonID !== 'replace' || step.slice.openStart || step.slice.openEnd ||
        step.slice.content.content.some(node => !node.isText)) return null;
    const $from = tr.before.resolve(step.from);
    const before = $from.parent;
    if (before.type !== schema.nodes.paragraph || before.attrs.key === null ||
        step.to > $from.end() || step.to < step.from) return null;
    const index = $from.index(0);
    const after = tr.doc.child(index);
    return { before, after, index, pos: $from.before(), textChanged: true };
}

function paragraphEdit(transactions) {
    let change;
    for (const tr of transactions) {
        if (!tr.docChanged) continue;
        const edit = inlineEdit(tr);
        if (!edit || (change && change.index !== edit.index)) return null;
        change = change ? { ...change, after: edit.after } : edit;
    }
    return change;
}

function normalizeParagraph(tr, node, pos) {
    const attrs = node.attrs.key === null ? nextParagraphAttrs(node.attrs) : node.attrs;
    if (attrs !== node.attrs) tr.setNodeMarkup(pos, null, attrs);
    const seen = new Set();
    node.forEach((run, offset) => {
        const origin = schema.marks.origin.isInSet(run.marks)?.attrs;
        const sameParagraph = origin?.key === attrs.key;
        if (sameParagraph && !seen.has(origin.id)) {
            seen.add(origin.id);
            return;
        }
        const from = pos + 1 + offset;
        tr.addMark(from, from + run.nodeSize, originMark(attrs.key, sameParagraph ? origin : null));
    });
}

function documentGuard() {
    return new Plugin({
        filterTransaction(tr, state) {
            if (!tr.docChanged) return true;
            if (mode === 'suggesting') return Boolean(suggestionTarget(tr, state));
            if (!canEdit) return false;
            if (inlineEdit(tr)) return true;
            const previousProtected = [];
            state.doc.forEach(node => {
                if (node.type === schema.nodes.protected) previousProtected.push(node);
            });
            let protectedIndex = 0;
            let lastSource = -1;
            const keys = new Set();
            let valid = true;
            tr.doc.forEach(node => {
                const { key } = node.attrs;
                if (key !== null && keys.has(key)) valid = false;
                keys.add(key);
                const source = sourceByKey.get(key);
                if (source !== undefined) {
                    if (source <= lastSource) valid = false;
                    lastSource = source;
                }
                if (node.type === schema.nodes.protected) {
                    const previous = previousProtected[protectedIndex++];
                    if (!previous || !node.eq(previous)) valid = false;
                }
            });
            return valid && protectedIndex === previousProtected.length;
        },
        appendTransaction(transactions, previous, state) {
            const changes = transactions.filter(tr => tr.docChanged);
            if (mode === 'suggesting' || !changes.length) return null;
            const edit = changes.length === 1 && inlineEdit(changes[0]);
            const tr = state.tr;
            if (edit) {
                if (edit.before !== edit.after) normalizeParagraph(tr, edit.after, edit.pos);
                if (tr.docChanged) inlineEdits.set(tr, {
                    ...edit, before: edit.after, after: tr.doc.child(edit.index), textChanged: false,
                });
            } else {
                const unchanged = new Set(previous.doc.children);
                state.doc.forEach((node, pos) => {
                    if (node.isTextblock && !unchanged.has(node)) normalizeParagraph(tr, node, pos);
                });
            }
            if (tr.docChanged && state.storedMarks) {
                const origin = schema.marks.origin.isInSet(state.storedMarks);
                const marks = origin?.attrs.key === tr.selection.$from.parent.attrs.key
                    ? state.storedMarks : withoutOrigin(state.storedMarks);
                tr.ensureMarks(marks);
            }
            return tr.docChanged ? tr : null;
        },
    });
}

function insertLineBreak(state, dispatch) {
    const { from, to } = state.selection;
    if (touchesProtected(state.doc, from, to)) {
        if (dispatch) showProtectedNotice();
    } else if (dispatch && canEdit) {
        dispatch(state.tr.insertText('\n').scrollIntoView());
    }
    return true;
}

function enterParagraph(state, dispatch) {
    const { from, to } = state.selection;
    if (touchesProtected(state.doc, from, to)) {
        if (dispatch) showProtectedNotice();
        return true;
    }
    const tr = state.tr.deleteSelection();
    const { $from } = tr.selection;
    if (!$from.parent.isTextblock) return true;
    const block = $from.parent;
    if (block.attrs.list && !block.content.size) {
        tr.setNodeMarkup($from.before(), null, { ...block.attrs, list: null });
        if (dispatch) dispatch(tr.scrollIntoView());
        return true;
    }
    const atEnd = $from.parentOffset === block.content.size;
    const atStart = $from.parentOffset === 0;
    const style = isHeading(block.attrs.style) && (atEnd || atStart) ? 'normal' : block.attrs.style;
    const attrs = nextParagraphAttrs(block.attrs, style);
    if (atStart && !atEnd) {
        tr.insert($from.before(), schema.nodes.paragraph.create(attrs));
        tr.setSelection(TextSelection.create(tr.doc, $from.before() + 1));
    } else {
        tr.split($from.pos, 1, [{ type: schema.nodes.paragraph, attrs }]);
        tr.setSelection(TextSelection.create(tr.doc, $from.pos + 2));
    }
    const marks = withoutOrigin(state.storedMarks ?? state.selection.$from.marks());
    if (marks.length) tr.ensureMarks(marks);
    if (dispatch) dispatch(tr.scrollIntoView());
    return true;
}

function joinParagraphs(direction) {
    return (state, dispatch) => {
        const { $cursor } = state.selection;
        if (!$cursor) return false;
        const backward = direction === 'backward';
        if ($cursor.parentOffset !== (backward ? 0 : $cursor.parent.content.size)) return false;
        const pos = backward ? $cursor.before() : $cursor.after();
        const { nodeBefore: left, nodeAfter: right } = state.doc.resolve(pos);
        if (!left?.isTextblock || !right?.isTextblock) return false;
        if (dispatch) {
            const tr = state.tr.join(pos);
            if (!sourceByKey.has(left.attrs.key) && sourceByKey.has(right.attrs.key)) {
                const attrs = left.content.size ? { ...left.attrs, key: right.attrs.key } : right.attrs;
                tr.setNodeMarkup(pos - left.nodeSize, null, attrs);
            }
            tr.setSelection(TextSelection.create(tr.doc, pos - 1));
            dispatch(tr.scrollIntoView());
        }
        return true;
    };
}

function withoutOrigin(marks) {
    return schema.marks.origin.removeFromSet(marks);
}

function plainClipboard(text) {
    const blocks = text.replace(/\r\n?/g, '\n').split('\n').map(line =>
        schema.nodes.paragraph.create(null, line ? schema.text(line) : null));
    return new Slice(Fragment.fromArray(blocks), 0, 0);
}

const plainPastes = new WeakSet();

function pasteContent(editor, event, slice) {
    if (mode === 'suggesting') {
        const text = event.clipboardData?.getData('text/plain').replace(/\r\n?/g, '\n');
        if (canSuggest() && text) replaceSuggestion(editor, text.split('\n'));
        return true;
    }
    if (!canEdit) return true;
    const { state } = editor;
    const { from, to, $from } = state.selection;
    if (touchesProtected(state.doc, from, to)) {
        showProtectedNotice();
        return true;
    }
    const plain = plainPastes.has(slice) || !event.clipboardData?.getData('text/html');
    const marks = withoutOrigin(state.storedMarks ?? $from.marks());
    const destination = plain ? marks : marks.filter(mark => valueMarks.includes(mark.type.name));
    const pasted = [];
    slice.content.forEach(node => {
        const content = [];
        const appendText = run => {
            if (!run.isText) return;
            const flags = plain ? [] : run.marks.filter(mark => markNames.includes(mark.type.name));
            content.push(schema.text(run.text, [...destination, ...flags]));
        };
        if (node.isTextblock) node.forEach(appendText);
        else if (node.isText) appendText(node);
        else return;
        const style = !plain && isHeading(node.attrs.style) ? node.attrs.style : null;
        if (node.isText && pasted.length) {
            pasted.at(-1).content = pasted.at(-1).content.append(Fragment.fromArray(content));
        } else {
            pasted.push({ content: Fragment.fromArray(content), style });
        }
    });
    if (!pasted.length || (pasted.length === 1 && !pasted[0].content.size)) return true;
    const tr = state.tr.deleteSelection();
    const cursor = tr.selection.$from;
    const parent = cursor.parent;
    if (!parent.isTextblock) return true;
    const style = isHeading(parent.attrs.style) ? 'normal' : parent.attrs.style;
    const last = pasted.length - 1;
    if (last === 0 && (parent.content.size || !pasted[0].style)) {
        tr.insert(cursor.pos, pasted[0].content);
        tr.setSelection(TextSelection.create(tr.doc, cursor.pos + pasted[0].content.size));
        editor.dispatch(tr.scrollIntoView());
        return true;
    }
    let end = cursor.before() + 1;
    const blocks = pasted.map(({ content, style: pastedStyle }, index) => {
        const pastedSize = content.size;
        if (index === 0) content = parent.content.cut(0, cursor.parentOffset).append(content);
        if (index === last) content = content.append(parent.content.cut(cursor.parentOffset));
        const attrs = index === 0 ? { ...parent.attrs } : nextParagraphAttrs(parent.attrs, style);
        if (pastedStyle && (index !== 0 || !cursor.parentOffset)) {
            attrs.style = pastedStyle;
            attrs.list = null;
        }
        const block = schema.nodes.paragraph.create(attrs, content);
        end += index === last ? pastedSize + (last === 0 ? cursor.parentOffset : 0) : block.nodeSize;
        return block;
    });
    tr.replaceWith(cursor.before(), cursor.after(), blocks);
    tr.setSelection(TextSelection.create(tr.doc, end));
    editor.dispatch(tr.scrollIntoView());
    return true;
}

function formatCommand(changes) {
    return (state, dispatch) => {
        const { from, to, $cursor } = state.selection;
        if (!canEdit || protectedFormattingTarget(state)) return true;
        const tr = state.tr;
        for (const [name, value] of Object.entries(changes)) {
            const type = schema.marks[name];
            if (name === 'highlight') {
                const mark = type.create({ value: value ?? 'none' });
                const colored = marks => Boolean(highlightColors[type.isInSet(marks)?.attrs.value]);
                if ($cursor) {
                    if (value !== null || colored(state.storedMarks ?? $cursor.marks())) tr.addStoredMark(mark);
                } else if (value !== null) {
                    tr.addMark(from, to, mark);
                } else {
                    state.doc.nodesBetween(from, to, (run, pos) => {
                        if (run.isText && colored(run.marks)) {
                            tr.addMark(Math.max(from, pos), Math.min(to, pos + run.nodeSize), mark);
                        }
                    });
                }
                continue;
            }
            const mark = value == null ? null : type.create({ value });
            if ($cursor) {
                tr.removeStoredMark(type);
                if (mark) tr.addStoredMark(mark);
            } else {
                tr.removeMark(from, to, type);
                if (mark) tr.addMark(from, to, mark);
            }
        }
        if (dispatch && (tr.docChanged || tr.storedMarksSet)) {
            dispatch(Object.hasOwn(changes, 'highlight') ? closeHistory(tr) : tr);
        }
        return true;
    };
}

const clearFormatting = formatCommand(Object.fromEntries(formatting.map(name => [name, null])));

function markCommand(name) {
    const command = toggleMark(schema.marks[name], null, { removeWhenPresent: false });
    return (state, dispatch) => {
        if (!canEdit || touchesProtected(state.doc, state.selection.from, state.selection.to)) return true;
        return command(state, dispatch);
    };
}

function editableSelection(state) {
    const { from, to, empty, $from } = state.selection;
    const blocks = [];
    if (empty && $from.parent.isTextblock) return [{ block: $from.parent, pos: $from.before() }];
    state.doc.nodesBetween(from, to, (block, pos) => {
        if (block.isTextblock && from < pos + block.nodeSize - 1 && to > pos + 1) blocks.push({ block, pos });
        return false;
    });
    return blocks;
}

function changeParagraph(attribute, value) {
    if (!canEdit || !view) return;
    const spacing = attribute === 'lineSpacing';
    const { state } = view;
    if (spacing && protectedFormattingTarget(state)) return;
    const tr = state.tr;
    const changes = spacing ? { lineSpacing: value, lineRule: null, lineTwips: null } : { [attribute]: value };
    for (const { block, pos } of editableSelection(state)) {
        if (block.attrs[attribute] !== value) {
            const layout = attribute === 'style' ? null : block.attrs.layout;
            tr.setNodeMarkup(pos, null, { ...block.attrs, ...changes, layout });
        }
    }
    if (tr.docChanged) {
        if (state.storedMarks) tr.ensureMarks(state.storedMarks);
        view.dispatch(spacing ? closeHistory(tr) : tr);
    }
}

function listCommand(list) {
    return (state, dispatch) => {
        const { from, to } = state.selection;
        if (!canEdit || touchesProtected(state.doc, from, to)) return true;
        const blocks = editableSelection(state);
        const value = blocks.every(({ block }) => block.attrs.list === list) ? null : list;
        const tr = state.tr;
        for (const { block, pos } of blocks) {
            if (block.attrs.list !== value) tr.setNodeMarkup(pos, null, { ...block.attrs, list: value });
        }
        if (dispatch && tr.docChanged) {
            if (state.storedMarks) tr.ensureMarks(state.storedMarks);
            dispatch(tr);
        }
        return true;
    };
}

function activeMark(state, mark) {
    const { empty, $from, from, to } = state.selection;
    if (empty) return String(Boolean(mark.isInSet(state.storedMarks ?? $from.marks())));
    let marked = false;
    let unmarked = false;
    state.doc.nodesBetween(from, to, node => {
        if (node.isText) {
            if (mark.isInSet(node.marks)) marked = true;
            else unmarked = true;
        }
    });
    return marked && unmarked ? 'mixed' : String(marked);
}

const mixedValue = Symbol('mixed');
function activeValue(state, mark, defaultValue = null) {
    const { empty, $from, from, to } = state.selection;
    const valueOf = marks => mark.isInSet(marks)?.attrs.value ?? defaultValue;
    if (empty) return valueOf(state.storedMarks ?? $from.marks());
    let value;
    let mixed = false;
    state.doc.nodesBetween(from, to, node => {
        if (!node.isText || mixed) return;
        const current = valueOf(node.marks);
        if (value === undefined) value = current;
        else if (current !== value) mixed = true;
    });
    return mixed ? mixedValue : value ?? defaultValue;
}

function updateSelect(select, value, inherited, unit = '') {
    const mixed = value === mixedValue || (value === null && inherited === mixedValue);
    const source = mixed ? 'mixed' : value === null ? 'inherited' : 'explicit';
    const label = select.getAttribute('aria-label');
    const reset = select.options[0];
    const resetText = source === 'inherited' ? `${inherited}${unit} (style)` : unit ? 'Use style size' : 'Use style font';
    if (reset.textContent !== resetText) reset.textContent = resetText;
    select.dataset.source = source;
    if (mixed) {
        select.selectedIndex = 1;
    } else {
        select.value = String(value ?? '');
        // The document may use a font or fractional point size outside the preset list.
        if (select.selectedIndex === -1) {
            const option = new Option(`${value}${unit}`, String(value));
            select.querySelector('[data-imported]')?.remove();
            option.dataset.imported = '';
            select.add(option);
            option.selected = true;
        }
    }
    const description = mixed ? 'Mixed values' : source === 'inherited'
        ? `${inherited}${unit} inherited from the paragraph style`
        : `${value}${unit} applied directly. Choose "${resetText}" to reset.`;
    select.title = `${label}: ${description}`;
    select.setAttribute('aria-description', description);
}

function inheritedSize(blocks) {
    // Lists render as paragraphs regardless of the underlying paragraph style.
    const sizes = blocks.map(({ block }) => block.attrs.list ? 12 : headingSizes[block.attrs.style] ?? 12);
    return sizes.every(size => size === sizes[0]) ? sizes[0] ?? 12 : mixedValue;
}

function updateHighlight(state) {
    const value = activeValue(state, schema.marks.highlight, 'none');
    const chosen = highlightPicker.setSelected(option => option.dataset.highlight === value);
    const name = value === mixedValue ? 'Mixed colors' : chosen?.getAttribute('aria-label') ??
        (value === 'none' ? 'No color' : value.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase());
    controls.highlight.setAttribute('aria-description', name);
    controls.highlight.title = `Text highlight color: ${name}`;
    controls.highlight.dataset.value = value === mixedValue ? 'mixed' : value;
    controls.highlight.style.setProperty('--highlight-color', highlightColors[value] ?? '');
}

function updateSpacing(blocks) {
    const first = blocks[0]?.block.attrs ?? {};
    const mixed = blocks.some(({ block }) => !sameSpacing(block.attrs, first));
    const selected = spacingPicker.setSelected(option => !mixed && Number(option.dataset.spacing) === first.lineSpacing);
    let label = 'Inherited';
    let description = 'Line spacing inherited from the paragraph style';
    if (mixed) {
        label = 'Mixed';
        description = 'Mixed line spacing';
    } else if (first.lineRule) {
        label = first.lineRule === 'exact' ? 'Exact' : 'At least';
        const rule = first.lineRule === 'exact' ? 'exactly' : 'at least';
        description = `Imported line spacing, ${rule} ${first.lineTwips / 20} pt`;
    } else if (first.lineSpacing != null) {
        label = String(first.lineSpacing);
        description = selected ? `${label} lines` : `Imported line spacing, ${label} lines`;
    }
    if (spacingValue.textContent !== label) spacingValue.textContent = label;
    controls.spacing.setAttribute('aria-description', description);
    controls.spacing.title = description;
}

function updateToolbar() {
    const { state } = view;
    const blocks = editableSelection(state);
    const enabled = canEdit && blocks.length > 0;
    const marksEnabled = enabled && !protectedFormattingTarget(state);
    controls.undo.disabled = !canEdit || undoDepth(state) === 0;
    controls.redo.disabled = !canEdit || redoDepth(state) === 0;
    controls.style.disabled = !enabled;
    const style = blocks[0]?.block.attrs.style ?? 'normal';
    updateStyle(blocks.every(({ block }) => block.attrs.style === style) ? style : null);
    for (const button of controls.marks) {
        button.disabled = !marksEnabled;
        button.setAttribute('aria-pressed', marksEnabled ? activeMark(state, schema.marks[button.dataset.mark]) : 'false');
    }
    for (const button of controls.alignments) {
        button.disabled = !enabled;
        button.setAttribute('aria-pressed', String(enabled && blocks.every(({ block }) => block.attrs.align === button.dataset.align)));
    }
    for (const control of [controls.font, controls.size, controls.color, controls.clear, controls.highlight, controls.spacing]) {
        control.disabled = !marksEnabled;
    }
    updateSelect(controls.font, activeValue(state, schema.marks.font), 'Aptos');
    updateSelect(controls.size, activeValue(state, schema.marks.size), inheritedSize(blocks), ' pt');
    const color = activeValue(state, schema.marks.color);
    controls.color.value = color === mixedValue ? '#000000' : color ?? '#000000';
    updateHighlight(state);
    updateSpacing(blocks);
    for (const [list, button] of [['bullet', controls.bullet], ['ordered', controls.ordered]]) {
        button.disabled = !marksEnabled;
        button.setAttribute('aria-pressed', String(marksEnabled && blocks.every(({ block }) => block.attrs.list === list)));
    }
    controls.findToggle.disabled = false;
    updateAuthoringToolbar();
    const { $head } = state.selection;
    const index = $head.index(0) - ($head.depth === 0 ? 1 : 0);
    const current = headings.findLast(heading => heading.index <= index);
    if (current !== currentHeading) {
        currentHeading?.button.removeAttribute('aria-current');
        current?.button.setAttribute('aria-current', 'location');
        currentHeading = current;
    }
}

const searchKey = new PluginKey('word-search');

function findMatches(doc, query, edit) {
    if (!query) return [];
    const literal = query.replace(/[.*+?^$(){}|[\]\\]/g, '\\$&');
    const pattern = new RegExp(literal, 'giu');
    const matches = [];
    function findInBlock(block, pos) {
        for (const match of blockText(block).matchAll(pattern)) {
            const offset = match.index;
            const end = offset + match[0].length;
            matches.push(block.isTextblock
                ? { from: pos + 1 + offset, to: pos + 1 + end }
                : { from: pos, to: pos + 1, readOnly: true, offset, end });
        }
    }
    if (edit) findInBlock(edit.after, edit.pos);
    else doc.forEach(findInBlock);
    return matches;
}

function hitDecorations(matches, active, include = () => true) {
    const decorations = [];
    const protectedHits = new Map();
    matches.forEach((match, index) => {
        if (!include(match.from)) return;
        const className = index === active ? 'find-match find-active' : 'find-match';
        if (match.readOnly) {
            if (!protectedHits.has(match.from)) protectedHits.set(match.from, []);
            protectedHits.get(match.from).push({ offset: match.offset, end: match.end, className });
        } else {
            decorations.push(Decoration.inline(match.from, match.to, { class: className }));
        }
    });
    for (const [pos, hits] of protectedHits) decorations.push(Decoration.node(pos, pos + 1, {}, { hits }));
    return decorations;
}

function listMarkers(doc) {
    const decorations = [];
    let number = 0;
    doc.forEach((block, pos) => {
        const list = block.attrs.list;
        number = list === 'ordered' ? number + 1 : 0;
        if (list) decorations.push(Decoration.node(pos, pos + block.nodeSize, {
            'data-marker': number ? number + '.' : '•',
        }));
    });
    return DecorationSet.create(doc, decorations);
}

function mapHit(match, mapping) {
    const from = mapping.map(match.from, 1);
    return from === match.from ? match : { ...match, from, to: match.to + from - match.from };
}

function editedSearchMatches(tr, previous, edit) {
    const matches = [];
    for (const match of previous.matches) {
        if (match.from >= edit.pos) break;
        matches.push(match);
    }
    for (const match of findMatches(tr.doc, previous.query, edit)) matches.push(match);
    const end = edit.pos + edit.before.nodeSize;
    for (const match of previous.matches) {
        if (match.from >= end) matches.push(mapHit(match, tr.mapping));
    }
    return matches;
}

function updateHitDecorations(tr, previous, matches, active, edit) {
    const oldActive = previous.matches[previous.active];
    const nextActive = matches[active];
    const mappedActive = oldActive && mapHit(oldActive, tr.mapping);
    const oldPositions = new Set();
    const newPositions = new Set();
    if (mappedActive?.from !== nextActive?.from || mappedActive?.offset !== nextActive?.offset) {
        if (oldActive) {
            oldPositions.add(oldActive.from);
            newPositions.add(mappedActive.from);
        }
        if (nextActive) {
            oldPositions.add(tr.mapping.invert().map(nextActive.from, 1));
            newPositions.add(nextActive.from);
        }
    }
    const remove = [];
    if (edit) {
        const oldEnd = edit.pos + edit.before.nodeSize;
        for (const decoration of previous.decorations.find(edit.pos, oldEnd)) {
            if (decoration.from >= edit.pos && decoration.from < oldEnd) remove.push(decoration);
        }
        for (const pos of oldPositions) {
            if (pos >= edit.pos && pos < oldEnd) oldPositions.delete(pos);
        }
    }
    for (const pos of oldPositions) {
        for (const decoration of previous.decorations.find(pos, pos)) {
            if (decoration.from === pos) remove.push(decoration);
        }
    }
    const end = edit && edit.pos + edit.after.nodeSize;
    return previous.decorations.remove(remove).map(tr.mapping, tr.doc).add(tr.doc,
        hitDecorations(matches, active, from => newPositions.has(from) || (edit && from >= edit.pos && from < end)));
}

function searchPlugin() {
    return new Plugin({
        key: searchKey,
        state: {
            init: (_, { doc }) => ({
                query: '', matches: [], active: -1, markers: listMarkers(doc), decorations: DecorationSet.empty,
            }),
            apply(tr, previous) {
                const action = tr.getMeta(searchKey);
                if (!action && !tr.docChanged) return previous;
                const edit = tr.docChanged ? inlineEdit(tr) : null;
                if (!action && edit?.textChanged === false) return previous;
                const query = action?.query ?? previous.query;
                const markers = !tr.docChanged || edit?.textChanged === false ? previous.markers
                    : edit ? previous.markers.map(tr.mapping, tr.doc) : listMarkers(tr.doc);
                if (!query) {
                    if (!previous.query && markers === previous.markers) return previous;
                    return { query, matches: [], active: -1, markers, decorations: DecorationSet.empty };
                }
                const rebuild = query !== previous.query || (tr.docChanged && !edit);
                const matches = rebuild ? findMatches(tr.doc, query)
                    : edit?.textChanged ? editedSearchMatches(tr, previous, edit) : previous.matches;
                let active = -1;
                if (matches.length) {
                    if (action?.direction) {
                        active = (previous.active + action.direction + matches.length) % matches.length;
                    } else {
                        const old = previous.matches[previous.active];
                        const from = action?.from ?? (old ? tr.mapping.map(old.from, -1) : tr.selection.from);
                        const offset = action ? 0 : old?.offset ?? 0;
                        active = matches.findIndex(match => match.from > from ||
                            (match.from === from && (match.offset ?? 0) >= offset));
                        if (active < 0) active = 0;
                    }
                }
                const decorations = rebuild ? DecorationSet.create(tr.doc, hitDecorations(matches, active))
                    : updateHitDecorations(tr, previous, matches, active, edit?.textChanged ? edit : null);
                return { query, matches, active, markers, decorations };
            },
        },
        props: {
            decorations: state => searchKey.getState(state).decorations,
            nodeViews: {
                protected(node, editor, _, decorations) {
                    const hitsOf = values => values.find(value => value.spec.hits)?.spec.hits;
                    const render = hits => DOMSerializer.renderSpec(document, protectedDOM(node, hits)).dom;
                    let hits = hitsOf(decorations);
                    const dom = render(hits);
                    const activate = event => {
                        const cell = authoringCell(event.target);
                        if (cell) selectTableCell(node, cell);
                        const object = event.target.closest('[data-object-edit]');
                        if (object) {
                            const selection = document.getSelection();
                            if (event.type === 'click' && selection && !selection.isCollapsed &&
                                selection.containsNode(object, true)) return;
                            openObjectEdit(node, object);
                            return;
                        }
                        const link = event.target.closest('[data-word-link]');
                        if (link) {
                            event.preventDefault();
                            const destination = Number(link.dataset.wordLink);
                            if (!Number.isSafeInteger(destination) || destination < 0) return;
                            const target = editor.dom.querySelector('#word-bookmark-' + destination);
                            target?.focus({ preventScroll: true });
                            target?.scrollIntoView({ block: 'start' });
                            return;
                        }
                        if (cell) {
                            if (event.type === 'keydown') openAuthoring('layout', cell);
                            else if (document.getSelection()?.isCollapsed) cell.focus({ preventScroll: true });
                            return;
                        }
                        const items = reviewsBySource.get(sourceByKey.get(node.attrs.key));
                        if (items) {
                            if (mode === 'viewing') return;
                            const target = event.target.closest('[data-revision-id], [data-comment-id]');
                            const item = items.find(item => item.id === (item.kind
                                ? target?.dataset.revisionId : target?.dataset.commentId)) ?? items[0];
                            openReviewItem(item);
                        } else if (!saveFailure) showNotice(dom.title);
                    };
                    dom.addEventListener('click', activate);
                    dom.addEventListener('focusin', event => {
                        const cell = authoringCell(event.target);
                        if (cell) selectTableCell(node, cell);
                    });
                    dom.addEventListener('keydown', event => {
                        if (event.key !== 'Enter' && event.key !== ' ') return;
                        if (event.target.closest('[data-word-link]')) return;
                        event.preventDefault();
                        activate(event);
                    });
                    const renderedMode = mode;
                    const renderedObjectEdits = objectEditsAvailable();
                    const renderedReviews = reviewsBySource.get(sourceByKey.get(node.attrs.key));
                    return {
                        dom,
                        // Keep ProseMirror from moving a click on the protected
                        // preview to a nearby editable caret in Suggesting.
                        stopEvent: event => event.type === 'keydown' ||
                            Boolean(event.target.closest?.('[data-word-link], [data-object-edit], [data-word-cell]')) ||
                            (mode === 'suggesting' && event.type === 'mousedown'),
                        update(newNode, newDecorations) {
                            if (!newNode.eq(node)) return false;
                            if (renderedMode !== mode || renderedObjectEdits !== objectEditsAvailable() ||
                                renderedReviews !== reviewsBySource.get(sourceByKey.get(node.attrs.key))) return false;
                            const nextHits = hitsOf(newDecorations);
                            if (nextHits !== hits) {
                                const next = render(nextHits);
                                if (node.attrs.layout?.table) retainTableBreaks(dom.firstElementChild, next.firstElementChild);
                                dom.replaceChildren(...next.childNodes);
                            }
                            hits = nextHits;
                            return true;
                        },
                    };
                },
            },
        },
    });
}

function updateFindControls() {
    const { query, matches, active } = searchKey.getState(view.state);
    controls.findCount.textContent = matches.length
        ? (active + 1) + ' of ' + matches.length : query ? 'No matches' : '';
    controls.findPrev.disabled = controls.findNext.disabled = !matches.length;
    controls.replaceOne.disabled = !canEdit || active < 0 || matches[active].readOnly;
    controls.replaceAll.disabled = !canEdit || !matches.some(match => !match.readOnly);
}

function dispatchSearch(action, scroll = true) {
    view.dispatch(view.state.tr.setMeta(searchKey, action));
    if (scroll) view.dom.querySelector('.find-active')?.scrollIntoView({ block: 'nearest' });
}

function openFind(replace = false) {
    const { selection, doc } = view.state;
    if (controls.findPanel.hidden) {
        const text = selection.$from.sameParent(selection.$to) ? doc.textBetween(selection.from, selection.to) : '';
        if (text && !text.includes('\n')) controls.findText.value = text;
        controls.findPanel.hidden = false;
        controls.findToggle.setAttribute('aria-expanded', 'true');
        dispatchSearch({ query: controls.findText.value, from: selection.from });
    }
    const input = replace && controls.findText.value ? controls.replaceText : controls.findText;
    input.focus();
    input.select();
}

function closeFind() {
    controls.findPanel.hidden = true;
    controls.findToggle.setAttribute('aria-expanded', 'false');
    dispatchSearch({ query: '' }, false);
    view.focus();
}

function replaceMatches(all) {
    if (!canEdit) return;
    const { matches, active } = searchKey.getState(view.state);
    const targets = all ? matches.filter(match => !match.readOnly) : [matches[active]];
    if (!targets.length || !targets[0] || targets[0].readOnly) return;
    const value = controls.replaceText.value;
    const tr = view.state.tr;
    for (const { from, to } of targets.slice().reverse()) {
        if (tr.doc.textBetween(from, to) === value) continue;
        const marks = tr.doc.resolve(from).nodeAfter?.marks ?? [];
        tr.replaceWith(from, to, value ? schema.text(value, marks) : Fragment.empty);
    }
    if (!tr.docChanged) {
        if (!all) dispatchSearch({ direction: 1 });
        return;
    }
    const from = all ? tr.selection.from : tr.mapping.map(targets[0].to, 1);
    tr.setMeta(searchKey, { from });
    view.dispatch(closeHistory(tr));
    view.dispatch(closeHistory(view.state.tr));
    view.dom.querySelector('.find-active')?.scrollIntoView({ block: 'nearest' });
}

function words(block) {
    if (!wordCounts.has(block)) {
        const text = blockText(block);
        let count = 0;
        if (segmenter) {
            for (const segment of segmenter.segment(text)) if (segment.isWordLike) count++;
        } else {
            count = text.match(/[\p{L}\p{N}]+/gu)?.length ?? 0;
        }
        wordCounts.set(block, count);
    }
    return wordCounts.get(block);
}

function headingText(block) {
    return isHeading(block.attrs.style) ? blockText(block).trim() : '';
}

function outlineHeading(block, index, text, previous) {
    const { key, style } = block.attrs;
    let heading = previous.get(key);
    if (!heading) {
        const item = document.createElement('li');
        const button = document.createElement('button');
        heading = { key, item, button };
        button.type = 'button';
        button.addEventListener('click', () => {
            const { doc } = view.state;
            const block = doc.maybeChild(heading.index);
            if (block?.attrs.key !== key) return;
            const pos = doc.resolve(0).posAtIndex(heading.index);
            const target = view.nodeDOM(pos);
            if (!target) return;
            if (block.isTextblock) {
                view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, pos + 1)));
                view.focus();
            }
            target.scrollIntoView({ block: 'start' });
        });
        item.append(button);
    }
    heading.index = index;
    heading.item.dataset.level = style.at(-1);
    if (heading.button.textContent !== text) heading.button.textContent = text;
    return heading;
}

function collectDocumentDetails(doc) {
    let wordCount = 0;
    let hasProtected = false;
    let hasParagraph = false;
    const previous = new Map(headings.map(heading => [heading.key, heading]));
    const next = [];
    doc.forEach((block, _, index) => {
        wordCount += words(block);
        hasProtected ||= !block.isTextblock && !reviewsBySource.has(sourceByKey.get(block.attrs.key));
        hasParagraph ||= block.isTextblock;
        const text = headingText(block);
        if (text) next.push(outlineHeading(block, index, text, previous));
    });
    if (next.length !== headings.length || next.some((heading, index) => heading !== headings[index])) {
        const items = document.createDocumentFragment();
        for (const heading of next) items.append(heading.item);
        controls.outlineItems.replaceChildren(items);
    }
    headings = next;
    return { doc, reviews: reviewsBySource, wordCount, hasProtected, hasParagraph };
}

function updateDocumentDetails(previousDoc, edit) {
    const { doc } = view.state;
    if (edit && documentDetails?.doc === previousDoc && documentDetails.reviews === reviewsBySource) {
        const before = headingText(edit.before);
        const after = headingText(edit.after);
        if (Boolean(before) === Boolean(after)) {
            documentDetails.doc = doc;
            documentDetails.wordCount += words(edit.after) - words(edit.before);
            if (before !== after) {
                const heading = headings.find(heading => heading.index === edit.index);
                heading.button.textContent = after;
            }
        }
    }
    if (documentDetails?.doc !== doc || documentDetails.reviews !== reviewsBySource) {
        documentDetails = collectDocumentDetails(doc);
    }
    const { wordCount, hasProtected, hasParagraph } = documentDetails;
    controls.outlineEmpty.hidden = headings.length > 0;
    const count = `${wordCount.toLocaleString()} ${wordCount === 1 ? 'word' : 'words'}`;
    if (controls.wordCount.value !== count) controls.wordCount.value = count;
    controls.protectedNote.hidden = !hasProtected || mode === 'viewing';
    byId('suggest-help').hidden = !hasParagraph;
    review.comment.hidden = !hasParagraph;
}

function showNotice(message = '', { retry = false, copy = false } = {}) {
    if (session.recoveryMessage) {
        message = message ? session.recoveryMessage + ' ' + message : session.recoveryMessage;
        retry = false;
        copy = true;
    }
    controls.notice.hidden = !message;
    if (controls.noticeText.textContent !== message) controls.noticeText.textContent = message;
    controls.retry.hidden = !retry;
    controls.copy.hidden = !copy;
}

function showProtectedNotice() {
    if (!saveFailure) showNotice('This selection includes a read-only block. Edit the text on either side separately.');
}

function dirty() {
    const doc = inlineDraft() ? draft.originalState.doc : view?.state.doc;
    if (!doc || doc === baseline) return false;
    if (dirtyBaseline !== baseline) {
        dirtyBaseline = baseline;
        dirtySnapshots = new WeakMap();
    }
    if (!dirtySnapshots.has(doc)) dirtySnapshots.set(doc, !doc.eq(baseline));
    return dirtySnapshots.get(doc);
}

function writeBlocked() {
    return Boolean(session.recoveryMessage || saveFailure?.conflict);
}

function setStatus(state, message) {
    controls.status.dataset.state = state;
    if (controls.status.textContent !== message) controls.status.textContent = message;
}

function updateSaveStatus() {
    const changed = dirty();
    controls.save.disabled = !canEdit || !changed || saving || writeBlocked();
    if (view) updateAuthoringToolbar();
    if (saving || reviewing || objectDraft?.saving) setStatus('saving', 'Saving…');
    else if (writeBlocked()) setStatus('error', 'Reload required');
    else if (saveFailure) setStatus('error', 'Save failed');
    else if (draft || objectDraft) setStatus('dirty', 'Draft');
    else if (changed) setStatus('dirty', 'Unsaved changes');
    else if (mode === 'viewing') setStatus('readonly', allowEditing || canReview ? 'Viewing' : 'Read-only');
    else setStatus('saved', autosaved ? 'Autosaved' : 'Saved');
}

function* revisionPictures(layout) {
    for (const block of layout?.blocks ?? []) {
        if (block.picture) yield block.picture;
        for (const table of tableLayouts(block.table))
        for (const row of table.rows) {
            for (const cell of row.cells) {
                for (const paragraph of cell.paragraphs) {
                    if (paragraph.picture) yield paragraph.picture;
                }
            }
        }
    }
}

function restoreRevisionPictures(data, revision, digest) {
    const invalid = () => new Error('The server returned invalid document pictures.');
    if (!digest || data.imageDigest !== digest) throw invalid();
    const previous = Array.from(revisionPictures(revision.layout), picture => picture.dataUrl);
    const pictures = Array.from(revisionPictures(data.layout));
    if (!previous.length || pictures.length !== previous.length || pictures.some((picture, index) =>
        picture.dataUrl !== '' || typeof previous[index] !== 'string' || !previous[index])) throw invalid();
    pictures.forEach((picture, index) => { picture.dataUrl = previous[index]; });
}

async function request(options, revision) {
    const response = await fetch(api, {
        cache: 'no-store', credentials: 'same-origin', headers: { Accept: 'application/json' }, ...options,
        redirect: options?.method === 'POST' ? 'manual' : 'follow',
    });
    const result = await response.json().catch(() => null);
    if (response.ok && result !== null) {
        if (result.imagesReused === true) {
            restoreRevisionPictures(result, revision, options?.headers?.['X-CellBridge-Image-Digest']);
        }
        return parseResponse(result);
    }
    const error = typeof result?.error === 'string' ? result.error : '';
    throw Object.assign(new Error(error || 'The server did not return a document.'), { status: response.status });
}

function useRevision(data, decision) {
    savedRevision = data;
    setPageSize(data.layout?.page);
    allowEditing = data.canEdit && !data.trackChanges;
    canReview = data.canReview ?? data.canEdit;
    if (!mode || (mode === 'editing' && !allowEditing) || (mode === 'suggesting' && !canReview)) {
        mode = allowEditing ? 'editing' : canReview ? 'suggesting' : 'viewing';
    }
    review.mode.options[0].disabled = !allowEditing;
    review.mode.options[1].disabled = !canReview;
    review.mode.title = data.trackChanges ? 'Track Changes is on. Submit edits as suggestions.' : 'Document mode';
    review.mode.parentElement.hidden = false;
    reviewsBySource = new Map();
    for (const item of [...(data.revisions ?? []), ...(data.comments ?? [])]) {
        if (!reviewsBySource.has(item.source)) reviewsBySource.set(item.source, []);
        reviewsBySource.get(item.source).push(item);
    }
    renderReviews(decision);
    controls.name.textContent = data.name;
    controls.name.title = data.name;
    document.title = `${data.name} · CellBridge`;
}

function mapSavedSources(snapshot, paragraphs) {
    if (snapshot.childCount !== paragraphs.length) return null;
    const blocks = new Map();
    const runs = new Map();
    for (let index = 0; index < paragraphs.length; index++) {
        const block = snapshot.child(index);
        const { source, readOnly, runs: saved } = paragraphs[index];
        if (readOnly === block.isTextblock) return null;
        if (source === null) continue;
        const { key } = block.attrs;
        blocks.set(key, source);
        if (readOnly) continue;
        if (saved.map(run => run.text).join('') !== block.textContent) return null;
        let savedIndex = 0;
        let savedEnd = saved[0]?.text.length ?? 0;
        block.forEach((run, offset) => {
            const origin = schema.marks.origin.isInSet(run.marks);
            if (origin?.attrs.key !== key) return;
            while (savedEnd <= offset) savedEnd += saved[++savedIndex].text.length;
            const sourceRun = saved[savedIndex].sourceRun;
            if (sourceRun != null) runs.set(origin.attrs.id, sourceRun);
        });
    }
    return { blocks, runs };
}

async function post(writer, change, revision = savedRevision) {
    const body = JSON.stringify({ version: revision.version, ...change });
    if (requestEncoder.encode(body).length > MAX_REQUEST_BYTES) {
        throw new Error('This document exceeds the 2 MiB browser save limit.');
    }
    const headers = { Accept: 'application/json', 'Content-Type': 'application/json', 'X-CellBridge-CSRF': revision.csrfToken };
    if (typeof revision.imageDigest === 'string' && /^[A-Fa-f0-9]{64}$/.test(revision.imageDigest)) {
        headers['X-CellBridge-Image-Digest'] = revision.imageDigest;
    }
    return writer.post(() => request({ method: 'POST', headers, body }, revision));
}

function sameMergeAuthority(base, other) {
    return other && base.mergeScope === other.mergeScope && other.canEdit &&
        (base.canReview ?? base.canEdit) === (other.canReview ?? other.canEdit) && !other.trackChanges &&
        other.csrfToken.trim() !== '';
}

function sameParagraphShape(a, b) {
    return a.source !== null && a.source === b.source && a.style === b.style && a.align === b.align &&
        (a.list ?? null) === (b.list ?? null) && a.readOnly === b.readOnly &&
        (a.readOnlyReason ?? null) === (b.readOnlyReason ?? null);
}

function sameRuns(a, b) {
    return a.length === b.length && a.every((run, index) => {
        const other = b[index];
        return run.text === other.text && (run.sourceRun ?? null) === (other.sourceRun ?? null) &&
            markNames.every(name => (run[name] === true) === (other[name] === true)) &&
            valueMarks.every(name => (run[name] ?? null) === (other[name] ?? null));
    });
}

function paragraphText(paragraph) {
    return paragraph.runs.map(run => run.text).join('');
}

function mergeParagraphs(snapshot, local, base, fresh) {
    if (local.length !== base.paragraphs.length || local.length !== fresh.paragraphs.length ||
        local.length !== baseline.childCount) return null;
    for (const kind of ['revisions', 'comments']) {
        if (JSON.stringify(base[kind] ?? []) !== JSON.stringify(fresh[kind] ?? [])) return null;
    }

    // Source indexes are positional. Text seen at more than one slot can only
    // be carried through when every occurrence stays unchanged.
    const baseText = base.paragraphs.map(paragraphText);
    const localText = local.map(paragraphText);
    const freshText = fresh.paragraphs.map(paragraphText);
    const firstSlots = new Map();
    const ambiguousText = new Set();
    for (const texts of [baseText, localText, freshText]) {
        texts.forEach((value, index) => {
            const firstSlot = firstSlots.get(value);
            if (firstSlot === undefined) firstSlots.set(value, index);
            else if (firstSlot !== index) ambiguousText.add(value);
        });
    }

    const merged = [...fresh.paragraphs];
    let hasLocalEdits = false;
    for (let index = 0; index < local.length; index++) {
        const before = base.paragraphs[index];
        const latest = fresh.paragraphs[index];
        const edited = local[index];
        const block = snapshot.child(index);
        const originalBlock = baseline.child(index);
        if (block.attrs.key !== originalBlock.attrs.key || !sameParagraphShape(edited, before) ||
            !sameParagraphShape(edited, latest)) return null;
        const changedLocally = !block.eq(originalBlock) || !sameSpacing(directSpacing(edited), before);
        const changedRemotely = !sameSpacing(before, latest) || !sameRuns(before.runs, latest.runs);
        const guarded = before.readOnly || reviewsBySource.has(before.source) ||
            ambiguousText.has(baseText[index]) || ambiguousText.has(localText[index]) || ambiguousText.has(freshText[index]);
        if ((changedLocally && changedRemotely) || (guarded && (changedLocally || changedRemotely))) return null;
        if (changedLocally) {
            merged[index] = edited;
            hasLocalEdits = true;
        }
    }
    return hasLocalEdits ? merged : null;
}

function canReconcileSave(snapshot) {
    return view.state.doc === snapshot && !view.composing && !draft && !reviewing && !objectDraft && mode === 'editing';
}

async function reconcileSave(attempt, snapshot, paragraphs) {
    attempt.checkSavePermission();
    const base = savedRevision;
    if (typeof base.mergeScope !== 'string' || !base.mergeScope.trim() || !canReconcileSave(snapshot)) return null;
    const fresh = await request().catch(() => null);
    attempt.checkSavePermission();
    if (!canReconcileSave(snapshot) || !sameMergeAuthority(base, fresh) || fresh.version === base.version ||
        fresh.version === '') return null;
    const merged = mergeParagraphs(snapshot, paragraphs, base, fresh);
    if (!merged) return null;

    // Freeze input while the retry is in flight so its response can replace
    // the editor state without discarding a newer edit or composition.
    reconciling = true;
    updateReviewControls();
    const saved = await post(attempt, { paragraphs: merged }, fresh);
    if (!canReconcileSave(snapshot) || !sameMergeAuthority(fresh, saved) ||
        saved.paragraphs.length !== merged.length ||
        merged.some((paragraph, index) => !sameParagraphShape(paragraph, saved.paragraphs[index]) ||
            !sameSpacing(directSpacing(paragraph), saved.paragraphs[index]) ||
            paragraphText(paragraph) !== paragraphText(saved.paragraphs[index]))) return null;
    return saved;
}

function replaceSavedDocument(paragraphs, select, layout = savedRevision.layout) {
    const query = searchKey.getState(view.state).query;
    sourceByKey.clear();
    sourceRuns.clear();
    baseline = makeDocument(paragraphs, layout);
    // Undo must not restore paragraphs from before a server-side change.
    view.updateState(EditorState.create({ doc: baseline, plugins: view.state.plugins, selection: select?.(baseline) }));
    if (query) dispatchSearch({ query }, false);
}

function refreshPosition(doc, $pos) {
    let index = Math.min($pos.index(0), doc.childCount);
    if ($pos.parent.isTextblock) {
        const text = $pos.parent.textContent;
        const block = doc.maybeChild(index);
        if (!block?.isTextblock || block.textContent !== text) {
            // An unchanged paragraph can move when a peer inserts or removes an earlier block.
            const matches = doc.children.filter(block => block.isTextblock && block.textContent === text);
            if (matches.length === 1 &&
                $pos.doc.children.filter(block => block.isTextblock && block.textContent === text).length === 1) {
                index = doc.children.indexOf(matches[0]);
            }
        }
    }
    const start = doc.resolve(0).posAtIndex(index);
    const block = doc.maybeChild(index);
    const offset = $pos.depth && block?.isTextblock ? 1 + Math.min($pos.parentOffset, block.content.size) : 0;
    return doc.resolve(start + offset);
}

function nativeProtectedSelection() {
    const selection = document.getSelection();
    if (selection?.rangeCount !== 1 || selection.isCollapsed) return null;
    const { anchorNode, focusNode } = selection;
    const dom = protectedPreview(anchorNode);
    if (!dom?.contains(focusNode)) return null;
    const pos = view.posAtDOM(dom, 0);
    const block = view.state.doc.nodeAt(pos);
    return block?.type === schema.nodes.protected ? { selection, dom, block } : null;
}

function uniqueProtectedPosition(doc, original) {
    // Source indexes can shift when a peer inserts or removes a paragraph.
    const text = blockText(original);
    let position = null;
    let matches = 0;
    doc.forEach((block, pos) => {
        if (block.type === schema.nodes.protected && block.attrs.reason === original.attrs.reason &&
            blockText(block) === text) {
            position = pos;
            matches++;
        }
    });
    return matches === 1 ? position : null;
}

function captureProtectedSelection() {
    const native = nativeProtectedSelection();
    if (!native) return null;
    const { selection, dom, block } = native;
    const anchor = previewTextOffset(dom, selection.anchorNode, selection.anchorOffset);
    const focus = previewTextOffset(dom, selection.focusNode, selection.focusOffset);
    return {
        block, dom, text: previewText(dom), anchor, focus,
        unique: uniqueProtectedPosition(view.state.doc, block) !== null,
    };
}

function* previewTextNodes(dom) {
    const walker = document.createTreeWalker(dom, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, node => {
        if (node.nodeType === Node.TEXT_NODE) return NodeFilter.FILTER_ACCEPT;
        return node.matches('.word-repeated-header') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_SKIP;
    });
    for (let node = walker.nextNode(); node; node = walker.nextNode()) yield node;
}

function previewText(dom) {
    if (!dom.classList.contains('word-table-wrap')) return dom.textContent;
    return Array.from(previewTextNodes(dom), node => node.data).join('');
}

function previewTextOffset(dom, node, offset) {
    const range = document.createRange();
    range.selectNodeContents(dom);
    range.setEnd(node, offset);
    if (!dom.classList.contains('word-table-wrap')) return range.toString().length;
    let length = 0;
    for (const text of previewTextNodes(dom)) {
        if (range.comparePoint(text, 0) > 0) break;
        if (text === node) return length + offset;
        length += text.length;
    }
    return length;
}

function previewTextPosition(dom, offset) {
    for (const node of previewTextNodes(dom)) {
        if (offset <= node.length) return [node, offset];
        offset -= node.length;
    }
    return null;
}

function refreshedProtectedPreview(saved) {
    if (!saved?.unique) return null;
    const pos = uniqueProtectedPosition(view.state.doc, saved.block);
    const dom = pos === null ? null : view.nodeDOM(pos);
    return dom && previewText(dom) === saved.text ? dom : null;
}

function installServerRevision(data) {
    const { selection } = view.state;
    const protectedSelection = captureProtectedSelection();
    const focused = document.activeElement;
    const scroll = [document.scrollingElement ?? document.documentElement, controls.outline, byId('review-content')]
        .map(element => ({ element, top: element.scrollTop, left: element.scrollLeft }));
    const focusFallback = review.items.contains(focused) ? byId('review-heading')
        : controls.outlineItems.contains(focused) ? controls.outline.querySelector('summary')
        : view.dom.contains(focused) || controls.tools.contains(focused) ? view.dom : null;

    useRevision(data);
    replaceSavedDocument(data.paragraphs, doc => {
        const head = refreshPosition(doc, selection.$head);
        if (protectedSelection) return Selection.near(head);
        if (selection instanceof TextSelection) {
            return TextSelection.between(selection.empty ? head : refreshPosition(doc, selection.$anchor), head);
        }
        const saved = selection.toJSON();
        return saved.type === 'all' ? Selection.fromJSON(doc, saved) : Selection.near(head);
    });
    autosaved = false;
    saveFailure = null;
    showNotice();
    updateDocumentDetails();
    updateReviewControls();
    const preview = refreshedProtectedPreview(protectedSelection);
    if (preview?.tabIndex >= 0 && (focused === protectedSelection.dom || focused === view.dom)) {
        preview.focus({ preventScroll: true });
    } else if (document.activeElement !== focused) focusFallback?.focus({ preventScroll: true });
    if (preview) {
        const anchor = previewTextPosition(preview, protectedSelection.anchor);
        const focus = previewTextPosition(preview, protectedSelection.focus);
        if (anchor && focus) document.getSelection().setBaseAndExtent(...anchor, ...focus);
    } else if (protectedSelection && !view.state.selection.empty) {
        // A document with only protected blocks has no editable caret position.
        document.getSelection().removeAllRanges();
    }
    for (const { element, top, left } of scroll) {
        if (element.scrollTop !== top) element.scrollTop = top;
        if (element.scrollLeft !== left) element.scrollLeft = left;
    }
}

async function save(automatic, attempt) {
    // A review command freezes input while the session saves outstanding edits.
    if (!allowEditing || !dirty() || saving || writeBlocked() || (automatic && saveFailure)) return false;
    const snapshot = view.state.doc;
    saving = true;
    saveFailure = null;
    showNotice();
    updateSaveStatus();
    try {
        const paragraphs = serialize(snapshot);
        const data = await post(attempt, { paragraphs }).catch(async error => {
            if (error.status !== 409) throw error;
            const reconciled = await reconcileSave(attempt, snapshot, paragraphs).catch(reconcileError => {
                if (session.isSaveUnavailable(reconcileError)) throw reconcileError;
                return null;
            });
            if (!reconciled) throw error;
            return reconciled;
        });
        if (reconciling) replaceSavedDocument(data.paragraphs, null, data.layout);
        else {
            const mapping = mapSavedSources(snapshot, data.paragraphs);
            if (!mapping) throw Object.assign(new Error('The saved document layout changed.'), { status: 409 });
            sourceByKey = mapping.blocks;
            sourceRuns = mapping.runs;
            baseline = snapshot;
        }
        autosaved = automatic;
        useRevision(data);
        updateReviewControls();
        updateDocumentDetails();
        updateToolbar();
        updateFindControls();
        if (dirty()) session.changed();
        return true;
    } catch (error) {
        if (session.isSaveUnavailable(error)) return false;
        const conflict = error.status === 409;
        saveFailure = { conflict };
        let message = error.status === 423 ? 'The document is locked. Close any active Word session and try saving again.' : error.message;
        if (conflict) message += ' Copy your edits before reloading.';
        showNotice(session.recoveryMessage ? '' : message, { copy: true });
        return false;
    } finally {
        saving = false;
        const wasReconciling = reconciling;
        reconciling = false;
        if (wasReconciling || session.recoveryMessage) updateReviewControls();
        else updateSaveStatus();
    }
}

const reviewDateFormat = new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' });
const reviewNames = {
    insert: 'Insertion', delete: 'Deletion', paragraphInsert: 'Inserted paragraph break',
    paragraphDelete: 'Deleted paragraph break',
};

function reviewName(item) {
    return reviewNames[item.kind] ?? (item.parentId != null ? 'Reply' : item.resolved ? 'Resolved comment' : 'Comment');
}

function reviewDate(item) {
    if (!item.date) return '';
    const date = new Date(item.date);
    return Number.isNaN(date.valueOf()) ? item.date : reviewDateFormat.format(date);
}

function reviewTitle(item) {
    return [reviewName(item), item.author, reviewDate(item)].filter(Boolean).join(' · ');
}

function element(tag, text, className) {
    const node = document.createElement(tag);
    node.textContent = text;
    if (className) node.className = className;
    return node;
}

function showPanel(open) {
    review.panel.hidden = !open;
    review.toggle.setAttribute('aria-expanded', String(open));
}

function reviewBlock(key) {
    let result;
    view.state.doc.forEach((block, pos) => {
        if (block.attrs.key === key) result = { block, pos };
    });
    return result;
}

function keyForSource(source) {
    for (const [key, index] of sourceByKey) if (index === source) return key;
}

function updateReviewNavigation() {
    const index = reviewRevisions.indexOf(currentReviewItem);
    const total = reviewRevisions.length;
    const position = `${index + 1} of ${total}`;
    if (review.position.textContent !== position) review.position.textContent = position;
    const disabled = !total || reviewing || reconciling || Boolean(draft || objectDraft);
    review.previous.setAttribute('aria-disabled', String(disabled || index === 0));
    review.next.setAttribute('aria-disabled', String(disabled || index === total - 1));
}

function selectReviewItem(item) {
    const previous = reviewCards.get(currentReviewItem);
    previous?.classList.remove('current');
    previous?.removeAttribute('aria-current');
    currentReviewItem = item;
    const card = reviewCards.get(item);
    card?.classList.add('current');
    card?.setAttribute('aria-current', 'true');
    updateReviewNavigation();
    return card;
}

function showReviewLocation(item, focus = false) {
    const target = reviewBlock(keyForSource(item.source));
    if (!target) return;
    const doc = view.state.doc;
    const block = view.nodeDOM(target.pos);
    const location = block => [...block.querySelectorAll('[data-revision-id], [data-comment-id]')].find(node =>
        item.kind ? node.dataset.revisionId === item.id : node.dataset.commentId === item.id) ?? block;
    function reveal() {
        const top = Math.max(0, chrome.getBoundingClientRect().bottom) + 8;
        let bottom = document.documentElement.clientHeight;
        if (!review.panel.hidden && getComputedStyle(review.panel).position === 'fixed') {
            bottom = Math.min(bottom, review.panel.getBoundingClientRect().top);
        }
        bottom -= 8;
        if (top >= bottom) return;
        const rect = location(view.nodeDOM(target.pos)).getBoundingClientRect();
        if (rect.top >= top && rect.bottom <= bottom) return;
        window.scrollBy(0, rect.top - top - Math.max(0, (bottom - top - rect.height) / 2));
    }
    location(block).scrollIntoView?.({ block: 'center', inline: 'nearest' });
    if (focus) block.focus({ preventScroll: true });
    reveal();
    if (!window.requestAnimationFrame) return;

    // Pagination runs in an animation frame and can schedule another pass if the editor width changes.
    const interaction = new AbortController();
    const stop = () => interaction.abort();
    for (const event of ['focusin', 'pointerdown', 'wheel', 'keydown']) {
        document.addEventListener(event, stop, { capture: true, signal: interaction.signal });
    }
    window.addEventListener('blur', stop, { signal: interaction.signal });
    function afterLayout() {
        if (interaction.signal.aborted || currentReviewItem !== item || review.panel.hidden || view.state.doc !== doc) {
            stop();
            return false;
        }
        reveal();
        return true;
    }
    requestAnimationFrame(() => {
        if (!afterLayout()) return;
        requestAnimationFrame(() => {
            afterLayout();
            stop();
        });
    });
}

function openReviewItem(item) {
    showPanel(true);
    const card = selectReviewItem(item);
    card?.focus({ preventScroll: true });
    card?.scrollIntoView?.({ block: 'nearest' });
}

function navigateReview(direction, button) {
    if (button.getAttribute('aria-disabled') === 'true') return;
    const current = reviewRevisions.indexOf(currentReviewItem);
    const index = current < 0 ? (direction > 0 ? 0 : reviewRevisions.length - 1) : current + direction;
    const item = reviewRevisions[index];
    selectReviewItem(item).scrollIntoView?.({ block: 'nearest' });
    showReviewLocation(item);
}

function reviewCard(item, hasReplies) {
    const card = element('article', '', 'review-card');
    card.tabIndex = -1;
    card.dataset.source = item.source;
    card.dataset[item.kind ? 'revisionId' : 'commentId'] = item.id;
    card.dataset.kind = item.kind ?? (item.parentId != null ? 'reply' : 'comment');
    card.setAttribute('aria-label', reviewTitle(item));
    const jump = element('button', reviewName(item), 'review-jump');
    jump.title = 'Show in document';
    jump.addEventListener('click', () => {
        selectReviewItem(item);
        showReviewLocation(item, true);
    });
    const author = element('div', item.author || 'Unknown author', 'review-author');
    if (item.date) author.append(element('time', reviewDate(item)));
    card.append(jump, author);
    if (item.kind === 'paragraphInsert' || item.kind === 'paragraphDelete') {
        card.append(element('p', item.kind === 'paragraphInsert'
            ? 'Accept to keep the break. Reject to join the paragraphs.'
            : 'Accept to join the paragraphs. Reject to keep the break.'));
    } else card.append(element('p', item.text));
    if (item.canReview === false) {
        card.append(element('p', 'Open this document in Word to review this item.', 'review-hint'));
    } else if (canReview && mode !== 'viewing') {
        const actions = element('div', '', 'review-actions');
        function action(kind, label) {
            const button = element('button', label);
            button.dataset.reviewAction = kind;
            button.addEventListener('click', () => {
                if (kind === 'deleteComment' && hasReplies &&
                    !window.confirm('Delete this comment and all its replies? This cannot be undone.')) return;
                const key = keyForSource(item.source);
                const change = { kind, id: item.id };
                if (kind === 'editInsertion' || kind === 'reply') {
                    beginDraft(key, change, item);
                } else void submitReview(key, change, button);
            });
            actions.append(button);
        }
        if (item.kind) {
            action('accept', 'Accept');
            action('reject', 'Reject');
            if (item.kind === 'insert') action('editInsertion', 'Edit insertion');
        } else {
            if (item.parentId == null) {
                if (!item.resolved) action('reply', 'Reply');
                action(item.resolved ? 'reopen' : 'resolve', item.resolved ? 'Reopen' : 'Resolve');
            }
            action('deleteComment', item.parentId == null ? 'Delete thread' : 'Delete reply');
        }
        card.append(actions);
    }
    return card;
}

function revisionAfterDecision({ source, start, preceding }) {
    // A decision can join this paragraph to the following one. The resolved position
    // still marks the boundary between the revisions before and after the decision.
    let remaining = preceding;
    const next = reviewRevisions.find(item => {
        if (item.source !== source) return item.source > source;
        if (item.start !== start) return item.start > start;
        return remaining-- === 0;
    });
    return next ?? reviewRevisions.at(-1);
}

function reviewDecisionPosition(source, id) {
    const index = reviewRevisions.findIndex(item => item.source === source && item.id === id);
    const target = reviewRevisions[index];
    if (!target) return;
    let preceding = 0;
    for (let i = index - 1; i >= 0; i--) {
        const item = reviewRevisions[i];
        if (item.source !== source || item.start !== target.start) break;
        preceding++;
    }
    return { source, start: target.start, preceding };
}

function renderReviews(decision) {
    const items = [...reviewsBySource.values()].flat().sort((a, b) => a.source - b.source || a.start - b.start);
    reviewRevisions = items.filter(item => item.kind);
    const revisions = reviewRevisions.length;
    const comments = items.filter(item => !item.kind && item.parentId == null).length;
    review.count.textContent = revisions + comments || '';
    byId('review-summary').textContent = items.length
        ? `${revisions} ${revisions === 1 ? 'change' : 'changes'} · ${comments} ${comments === 1 ? 'thread' : 'threads'}`
        : 'No changes or comments.';
    const replies = new Map();
    for (const item of items) {
        if (item.parentId == null) continue;
        if (!replies.has(item.parentId)) replies.set(item.parentId, []);
        replies.get(item.parentId).push(item);
    }
    const cards = document.createDocumentFragment();
    reviewCards = new Map();
    for (const item of items) {
        if (item.parentId != null) continue;
        const card = reviewCard(item, !item.kind && replies.has(item.id));
        reviewCards.set(item, card);
        cards.append(card);
        if (item.kind) continue;
        const pending = [...(replies.get(item.id) ?? [])];
        for (const reply of pending) {
            const replyCard = reviewCard(reply, false);
            reviewCards.set(reply, replyCard);
            cards.append(replyCard);
            for (const child of replies.get(reply.id) ?? []) pending.push(child);
        }
    }
    review.items.replaceChildren(cards);
    selectReviewItem(decision ? revisionAfterDecision(decision) : items.find(item =>
        item.id === currentReviewItem?.id && item.source === currentReviewItem.source &&
        item.kind === currentReviewItem.kind));
}

function updateReviewControls() {
    const reviewBusy = reviewing || Boolean(draft);
    const busy = reviewBusy || reconciling || Boolean(objectDraft);
    if (reviewBusy || objectDraft) window.addEventListener('beforeunload', warnAboutDraft);
    else window.removeEventListener('beforeunload', warnAboutDraft);
    canEdit = allowEditing && mode === 'editing' && !busy;
    document.body.dataset.mode = mode;
    review.mode.value = mode;
    review.mode.disabled = busy || (!canReview && !allowEditing);
    review.comment.disabled = busy || !canReview || mode === 'viewing' || writeBlocked();
    review.close.disabled = Boolean(draft && draft.change.kind !== 'suggest');
    review.input.readOnly = reviewing;
    review.cancel.disabled = reviewing;
    updateReviewNavigation();
    if (!inlineDraft()) controls.copy.textContent = 'Copy document text';
    for (const button of review.items.querySelectorAll('[data-review-action]')) {
        button.disabled = busy || writeBlocked();
    }
    if (draft) updateDraft();
    if (!view) return;
    view.setProps({ editable: editorIsEditable });
    updateToolbar();
    updateFindControls();
    updateSaveStatus();
}

function inlineDraft() {
    return draft?.change.kind === 'suggest';
}

function canSuggest() {
    return mode === 'suggesting' && canReview && !reviewing && !reconciling && !objectDraft && !writeBlocked() &&
        (!draft || inlineDraft());
}

function editorIsEditable() {
    return canEdit || canSuggest();
}

const suggestionSelection = new PluginKey('suggestionSelection');

function draftSize(doc) {
    return draft.originals.length + doc.childCount - draft.originalState.doc.childCount;
}

function suggestSelection({ doc }, { $from, $to }) {
    if (!$from.parent.isTextblock || !$to.parent.isTextblock || nativeFormattingTargetIsProtected()) return null;
    const index = $from.index(0);
    const last = $to.index(0);
    if (inlineDraft()) {
        return index >= draft.index && last < draft.index + draftSize(doc) ? { index, last } : null;
    }
    const firstSource = sourceByKey.get($from.parent.attrs.key);
    for (let i = index; i <= last; i++) {
        const block = doc.child(i);
        const source = sourceByKey.get(block.attrs.key);
        if (!block.isTextblock || source == null || source !== firstSource + i - index) return null;
    }
    return { index, last };
}

function suggestionTarget(tr, state) {
    if (!canSuggest()) return null;
    const active = inlineDraft();
    const selection = active
        ? { index: draft.index, last: draft.index + draftSize(state.doc) - 1 }
        : suggestSelection(state, tr.getMeta(suggestionSelection) ?? state.selection);
    if (!selection) return null;
    const { index, last } = selection;
    const delta = tr.doc.childCount - state.doc.childCount;
    const end = last + 1 + delta;
    if (end <= index || !tr.doc.child(index).sameMarkup(state.doc.child(index)) ||
        tr.doc.children.some((block, i) => {
            if (i < index) return !block.eq(state.doc.child(i));
            if (i >= end) return !block.eq(state.doc.child(i - delta));
            return !block.isTextblock || block.textContent.includes(suggestionSeparator);
        })) return null;
    const original = state.doc.children.slice(index, last + 1);
    const changed = tr.doc.children.slice(index, end);
    if (suggestionText(original) === suggestionText(changed)) return null;
    return { index, original };
}

function replaceSuggestion(editor, lines, selection = editor.state.selection) {
    const { state } = editor;
    const target = suggestSelection(state, selection);
    if (!target) {
        showSuggestionNotice();
        return;
    }
    const { $from, $to } = selection;
    if ($from.sameParent($to) && lines.length === 1) {
        editor.dispatch(state.tr.insertText(lines[0], $from.pos, $to.pos).scrollIntoView());
        return;
    }
    const first = $from.parent;
    const prefix = first.content.cut(0, $from.parentOffset);
    const suffix = $to.parent.content.cut($to.parentOffset);
    const marks = state.storedMarks ?? $from.marks();
    const blocks = lines.map((line, i) => {
        let content = line ? Fragment.from(schema.text(line, marks)) : Fragment.empty;
        if (i === 0) content = prefix.append(content);
        if (i === lines.length - 1) content = content.append(suffix);
        return i === 0 ? first.copy(content) : schema.nodes.paragraph.create(nextParagraphAttrs(first.attrs), content);
    });
    const pos = $from.before();
    const tr = state.tr.replaceWith(pos, $to.after(), blocks);
    const caret = pos + blocks.reduce((size, block) => size + block.nodeSize, 0) - 1 - suffix.size;
    tr.setSelection(TextSelection.create(tr.doc, caret))
        .setMeta(suggestionSelection, selection);
    editor.dispatch(tr.scrollIntoView());
}

// The separator distinguishes paragraph marks from soft breaks inside a paragraph.
const suggestionSeparator = '\0';
const suggestionText = blocks => blocks.map(block => block.textContent).join(suggestionSeparator);
const suggestedBlocks = doc => doc.children.slice(draft.index, draft.index + draftSize(doc));
const suggestionLabel = () => draft.originals.length === 1 && draftSize(view.state.doc) === 1 ? 'paragraph' : 'text';

function suggestionPoint(blocks, offset) {
    for (let index = 0; index < blocks.length; index++) {
        const length = blocks[index].content.size;
        if (offset <= length) return { index, offset };
        offset -= length + 1;
    }
}

// Match the server's contiguous text replacement, including UTF-16 surrogate boundaries.
function suggestionRange(before, after) {
    let start = 0;
    let oldEnd = before.length;
    let newEnd = after.length;
    const splitsSurrogate = (text, offset) => offset > 0 && /[\uDC00-\uDFFF]/.test(text.charAt(offset));
    while (start < oldEnd && start < newEnd && before[start] === after[start]) start++;
    if (splitsSurrogate(before, start) || splitsSurrogate(after, start)) start--;
    while (oldEnd > start && newEnd > start && before[oldEnd - 1] === after[newEnd - 1]) {
        oldEnd--;
        newEnd--;
    }
    if (splitsSurrogate(before, oldEnd) || splitsSurrogate(after, newEnd)) {
        oldEnd++;
        newEnd++;
    }
    return { start, oldEnd, newEnd };
}

function decorateSuggestion(decorations, doc) {
    const blocks = suggestedBlocks(doc);
    const { start, oldEnd, newEnd } = suggestionRange(draft.initial, suggestionText(blocks));
    const first = suggestionPoint(blocks, start);
    const last = suggestionPoint(blocks, newEnd);
    const posAt = index => doc.resolve(0).posAtIndex(draft.index + index);
    const from = posAt(first.index) + 1 + first.offset;
    for (let index = first.index; index <= last.index; index++) {
        const pos = posAt(index) + 1;
        const left = index === first.index ? first.offset : 0;
        const right = index === last.index ? last.offset : blocks[index].content.size;
        if (right > left) decorations.push(Decoration.inline(pos + left, pos + right, { class: 'suggest-insert' }));
        if (index < last.index) {
            decorations.push(Decoration.widget(pos + right, () => element('ins', '¶', 'suggest-insert'),
                { key: `suggest-break-${index}`, ignoreSelection: true }));
        }
    }
    if (oldEnd > start) {
        decorations.push(Decoration.widget(from, () => {
            const deleted = element('del', '', 'suggest-delete');
            const first = suggestionPoint(draft.originals, start);
            const last = suggestionPoint(draft.originals, oldEnd);
            const serializer = DOMSerializer.fromSchema(schema);
            for (let index = first.index; index <= last.index; index++) {
                const block = draft.originals[index];
                const left = index === first.index ? first.offset : 0;
                const right = index === last.index ? last.offset : block.content.size;
                if (index > first.index) deleted.append('¶');
                deleted.append(serializer.serializeFragment(block.content.cut(left, right)));
            }
            return deleted;
        }, { key: `suggest-delete-${start}-${oldEnd}`, side: -1, marks: [], ignoreSelection: true }));
    }
    decorations.push(Decoration.widget(posAt(blocks.length), suggestion.actions, {
        key: 'suggest-actions', side: -1, stopEvent: () => true, ignoreSelection: true,
    }));
}

let reviewDecorationCache;

function mapReviewDecorations(before, after, transactions) {
    if (reviewDecorationCache?.doc !== before || reviewDecorationCache.draft) return;
    for (const tr of transactions) {
        if (tr.docChanged && inlineEdit(tr).textChanged) {
            reviewDecorationCache.decorations = reviewDecorationCache.decorations.map(tr.mapping, tr.doc);
        }
    }
    reviewDecorationCache.doc = after;
}

function reviewDecorations({ doc }) {
    const decorations = [];
    const editable = objectEditsAvailable();
    const activeDraft = inlineDraft() ? draft : null;
    const cached = reviewDecorationCache;
    if (cached?.doc === doc && cached.mode === mode && cached.editable === editable &&
        cached.reviews === reviewsBySource && cached.draft === activeDraft) return cached.decorations;
    doc.forEach((block, pos) => {
        const end = pos + block.nodeSize;
        if (editable && !block.isTextblock && (block.attrs.layout?.table || block.attrs.layout?.picture?.canEdit)) {
            decorations.push(Decoration.node(pos, end, { 'data-editable-objects': '' }));
        }
        const items = !block.isTextblock && reviewsBySource.get(sourceByKey.get(block.attrs.key));
        if (items) {
            const attrs = mode === 'editing' ? {} : { 'data-review-mode': mode };
            decorations.push(Decoration.node(pos, end, attrs, { items }));
        }
    });
    if (activeDraft) decorateSuggestion(decorations, doc);
    reviewDecorationCache = {
        doc, mode, editable, reviews: reviewsBySource, draft: activeDraft,
        decorations: DecorationSet.create(doc, decorations),
    };
    return reviewDecorationCache.decorations;
}

function updateDraft() {
    const { change, initial } = draft;
    if (inlineDraft()) {
        controls.copy.textContent = `Copy suggested ${suggestionLabel()}`;
        suggestion.submit.disabled = reviewing || writeBlocked() || view.composing ||
            suggestionText(suggestedBlocks(view.state.doc)) === initial;
        suggestion.cancel.disabled = reviewing;
        return;
    }
    const value = review.input.value;
    review.submit.disabled = reviewing || writeBlocked() || value === initial ||
        (['comment', 'reply'].includes(change.kind) && !value.trim());
}

function focusDraft() {
    if (inlineDraft()) {
        view.focus();
        return;
    }
    showPanel(true);
    review.input.focus();
    review.form.scrollIntoView?.({ block: 'nearest' });
}

function beginDraft(key, change, item) {
    if (reviewing || reconciling || !canReview || mode === 'viewing' || writeBlocked()) return;
    if (draft) return focusDraft();
    const target = reviewBlock(key);
    if (!target) return;
    const original = blockText(target.block);
    const initial = change.kind === 'editInsertion' ? item.text : '';
    draft = { key, change, initial };
    const labels = {
        editInsertion: 'Edit insertion', reply: 'Reply', comment: 'Add comment',
    };
    byId('review-label').textContent = labels[change.kind];
    byId('review-context').textContent = item ? item.text
        : original.slice(change.start, change.start + change.length) || 'Empty paragraph';
    review.input.value = initial;
    review.form.hidden = false;
    if (!saveFailure) showNotice();
    updateReviewControls();
    focusDraft();
    if (change.kind === 'editInsertion') review.input.select();
}

function clearDraft() {
    const originalState = draft.originalState;
    const query = originalState && searchKey.getState(view.state).query;
    draft = null;
    suggestion.actions.hidden = true;
    if (originalState) {
        view.updateState(originalState);
        if (searchKey.getState(originalState).query !== query) dispatchSearch({ query }, false);
    }
    review.form.hidden = true;
    review.input.value = '';
    updateReviewControls();
}

function addComment() {
    if (review.comment.disabled || review.comment.hidden) return;
    const { doc, selection } = view.state;
    let { $from, $to } = selection;
    // Protected previews can have native selections outside ProseMirror's text positions.
    const native = document.getSelection();
    if (native.rangeCount && view.dom.contains(native.anchorNode) && view.dom.contains(native.focusNode)) {
        const range = native.getRangeAt(0);
        const from = view.posAtDOM(range.startContainer, range.startOffset);
        const to = view.posAtDOM(range.endContainer, range.endOffset);
        if (from >= 0 && to >= 0) {
            $from = doc.resolve(from);
            $to = doc.resolve(to);
        }
    }
    if (!$from.sameParent($to) || !$from.parent.isTextblock) {
        showNotice('Select text within one editable paragraph to comment.');
        return;
    }
    const start = $from.pos === $to.pos ? 0 : $from.parentOffset;
    const length = $from.pos === $to.pos ? $from.parent.content.size : $to.pos - $from.pos;
    beginDraft($from.parent.attrs.key, { kind: 'comment', start, length });
}

function objectEditsAvailable() {
    return mode === 'editing' && allowEditing && !writeBlocked();
}

function authoringCell(element) {
    const cell = element.closest('td, th');
    return cell?.matches('[data-word-cell]') && cell.closest('table') === element.closest('table') &&
        !cell.closest('[inert]') ? cell : null;
}

function selectTableCell(node, cell) {
    if (!canEdit || writeBlocked() || selectedTableCell?.cell === cell) return;
    const { key, layout } = node.attrs;
    const { row, column, tableIndex } = cell.dataset;
    const table = Array.from(tableLayouts(layout?.table)).find(item => (item.tableIndex ?? 0) === Number(tableIndex));
    if (!table?.canEditStructure) return;
    clearTableCell();
    selectedTableCell = { cell, key, layout, table, row: Number(row), column: Number(column) };
    cell.classList.add('word-cell-selected');
    updateAuthoringToolbar();
}

function clearTableCell() {
    selectedTableCell?.cell.classList.remove('word-cell-selected');
    selectedTableCell = null;
}

function updateAuthoringToolbar() {
    const enabled = canEdit && !writeBlocked();
    authoring.insertTable.disabled = authoring.insertPicture.disabled = !enabled;
    authoring.layout.disabled = !enabled || !view.dom.contains(selectedTableCell?.cell);
    authoring.layout.title = authoring.layout.disabled ? 'Select a table cell to edit its layout' : 'Edit selected table cell';
}

function insertionAnchor() {
    if (view.dom.contains(selectedTableCell?.cell)) return selectedTableCell.key;
    const { doc, selection: { $to } } = view.state;
    const index = $to.index(0) - ($to.depth === 0 ? 1 : 0);
    return doc.maybeChild(Math.max(0, index))?.attrs.key;
}

function openAuthoring(kind, trigger) {
    if (!canEdit || writeBlocked() || view.composing) return;
    const target = kind === 'layout' ? selectedTableCell : null;
    if (kind === 'layout' && (!target || !view.dom.contains(target.cell) ||
        !sameObjectLayout(target.layout, sourceByKey.get(target.key)))) return;
    showAuthoringDialog({ kind, trigger, target, key: target?.key ?? insertionAnchor(), authoring: true });
}

function showAuthoringDialog(pending) {
    const { kind, target } = pending;
    const upload = kind === 'upload';
    const insert = kind === 'insertTable';
    objects.title.textContent = upload ? 'Insert picture' : insert ? 'Insert table' : 'Table layout';
    objects.textFields.hidden = objects.pictureFields.hidden = authoring.cellLayout.hidden = true;
    authoring.tableFields.hidden = upload;
    authoring.uploadFields.hidden = !upload;
    authoring.actionField.hidden = insert;
    authoring.context.textContent = target
        ? `${target.table.tableIndex ? 'Nested table, row' : 'Row'} ${target.row + 1}, column ${target.column + 1}` : '';
    authoring.action.value = '';
    authoring.file.value = authoring.alt.value = '';
    clearPicturePreview();
    objects.error.textContent = objects.status.textContent = '';
    objectDraft = pending;
    updateAuthoringFields();
    updateReviewControls();
    updateObjectControls();
    if (!objects.dialog.open) objects.dialog.showModal();
    (upload ? authoring.file : insert ? authoring.rows : authoring.action).focus();
    if (insert) authoring.rows.select();
}

function updateAuthoringFields() {
    const { kind, target } = objectDraft;
    const action = authoring.action.value;
    const insert = kind === 'insertTable' || action === 'insertNested';
    authoring.grid.hidden = !insert && action !== 'merge';
    const padding = action === 'cellPadding';
    authoring.sizeField.hidden = !padding && action !== 'rowHeight' && action !== 'columnWidth';
    authoring.colorField.hidden = action !== 'fill' && action !== 'border';
    const table = target?.table;
    const cell = target?.cell;
    const columns = table?.columns.length ?? 0;
    const rows = table?.rows.length ?? 0;
    authoring.help.textContent = '';
    if (insert || action === 'merge') {
        authoring.rows.max = insert ? '512' : rows - target.row;
        authoring.columns.max = insert ? '128' : columns - target.column;
        authoring.rows.value = insert ? 3 : Number(authoring.columns.max) === 1 ? 2 : 1;
        authoring.columns.value = insert ? 3 : Math.min(2, Number(authoring.columns.max));
        if (!insert) authoring.help.textContent = 'The selection starts at this cell and extends down and right.';
    }
    if (target) {
        const index = table.tableIndex ?? 0;
        const cellsWithTables = Array.from(cell.closest('table').querySelectorAll(`[data-table-index="${index}"]:not([inert] *)`))
            .filter(cell => cell.querySelector(':scope > .word-table'));
        const affectedRow = cellsWithTables.some(cell => Number(cell.dataset.row) === target.row);
        const affectedColumn = cellsWithTables.some(cell => target.column >= Number(cell.dataset.column) &&
            target.column < Number(cell.dataset.column) + cell.colSpan);
        authoring.action.querySelector('[value="deleteTable"]').disabled = cellsWithTables.length !== 0;
        authoring.action.querySelector('[value="deleteRow"]').disabled = rows <= 1 || affectedRow;
        authoring.action.querySelector('[value="deleteColumn"]').disabled = columns <= 1 || affectedColumn;
        authoring.action.querySelector('[value="insertNested"]').disabled = table.canInsertNestedTable !== true;
        authoring.action.querySelector('[value="split"]').disabled = cell.rowSpan < 2 && cell.colSpan < 2;
        authoring.action.querySelector('[value="merge"]').disabled = cellsWithTables.includes(cell) ||
            cell.rowSpan > 1 || cell.colSpan > 1 ||
            (rows - target.row < 2 && columns - target.column < 2);
    }
    if (!authoring.sizeField.hidden) {
        const height = action === 'rowHeight';
        authoring.sizeLabel.textContent = padding ? 'Cell padding (pt)' : height ? 'Row height (pt)' : 'Column width (pt)';
        const twips = height ? table.rows[target.row].heightTwips : table.columns[target.column];
        authoring.size.min = padding ? '0' : '1';
        authoring.size.value = padding ? 7.2 : twips ? twips / 20 : height ? 24 : 72;
    }
    if (!authoring.colorField.hidden) {
        const fill = action === 'fill';
        authoring.colorLabel.textContent = fill ? 'Fill color' : 'Border color';
        authoring.color.value = fill ? '#dbeafe' : '#334155';
    }
    if (action.startsWith('delete')) {
        authoring.help.textContent = 'This removes the contents along with the ' + action.slice(6).toLowerCase() + '.';
    }
}

const pictureUploadLimit = Math.floor(1.4 * 1024 * 1024);

function clearPicturePreview() {
    authoring.preview.hidden = true;
    authoring.image.removeAttribute('src');
    authoring.pictureSize.textContent = '';
}

function readPictureData(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result.slice(reader.result.indexOf(',') + 1));
        reader.onerror = () => reject(new Error('The picture file could not be read.'));
        reader.readAsDataURL(file);
    });
}

function pictureDimensions(url) {
    return new Promise((resolve, reject) => {
        const image = new Image();
        image.onload = () => {
            const { naturalWidth, naturalHeight } = image;
            if (!naturalWidth || !naturalHeight) {
                reject(new Error('This picture could not be opened.'));
                return;
            }
            const page = savedRevision.layout?.page;
            const fitWidth = Math.max(1, (page?.width ?? 612) - (page?.left ?? 72) - (page?.right ?? 72));
            const fitHeight = Math.max(1, (page?.height ?? 792) - (page?.top ?? 72) - (page?.bottom ?? 72));
            const scale = Math.min(0.75, Math.min(1440, fitWidth) / naturalWidth, Math.min(1440, fitHeight) / naturalHeight);
            const points = pixels => Math.max(1, Number((pixels * scale).toFixed(2)));
            resolve({ width: points(naturalWidth), height: points(naturalHeight) });
        };
        image.onerror = () => reject(new Error('This picture could not be opened.'));
        image.src = url;
    });
}

async function previewPicture() {
    const pending = objectDraft;
    const [file] = authoring.file.files;
    pending.image = null;
    pending.read = {};
    const read = pending.read;
    const isCurrent = () => objectDraft === pending && pending.read === read;
    clearPicturePreview();
    objects.error.textContent = '';
    updateObjectControls();
    if (!file) return;
    try {
        if (file.size > pictureUploadLimit) throw new Error('Choose a picture under 1.4 MiB.');
        const data = await readPictureData(file);
        const type = data.startsWith('iVBORw0KGg') ? 'png' : data.startsWith('/9j/') ? 'jpeg' : null;
        if (!type) throw new Error('Choose a PNG or JPEG picture.');
        if (!isCurrent()) return;
        const url = `data:image/${type};base64,${data}`;
        const dimensions = await pictureDimensions(url);
        if (!isCurrent()) return;
        pending.image = { data, ...dimensions };
        authoring.image.src = url;
        authoring.pictureSize.textContent = `${dimensions.width} × ${dimensions.height} pt`;
        authoring.preview.hidden = false;
    } catch (error) {
        if (isCurrent()) objects.error.textContent = error.message;
    } finally {
        if (isCurrent()) updateObjectControls();
    }
}

function authoringChange(pending) {
    if (pending.kind === 'upload') {
        if (!pending.image) return null;
        if (authoring.alt.value.length > 256) {
            objects.error.textContent = 'Alternative text must be 256 characters or fewer.';
            authoring.alt.focus();
            return null;
        }
        return { pictureInsert: { ...pending.image, alt: authoring.alt.value } };
    }
    const tableEdit = {};
    if (!authoring.grid.hidden) {
        if (!authoring.rows.reportValidity() || !authoring.columns.reportValidity()) return null;
        tableEdit.rows = authoring.rows.valueAsNumber;
        tableEdit.columns = authoring.columns.valueAsNumber;
    }
    if (pending.kind === 'insertTable' || authoring.action.value === 'insertNested') {
        if (tableEdit.rows * tableEdit.columns > 4000) {
            objects.error.textContent = 'Choose a table with 4,000 cells or fewer.';
            return null;
        }
        if (pending.kind === 'insertTable') return { tableEdit: { kind: 'insert', ...tableEdit } };
    }
    const { row, column, cell, table } = pending.target;
    const action = authoring.action.value;
    Object.assign(tableEdit, { kind: action, row, column });
    if (table.tableIndex) tableEdit.tableIndex = table.tableIndex;
    if (action === 'rowBefore' || action === 'rowAfter') {
        tableEdit.kind = 'insertRow';
        if (action === 'rowAfter') tableEdit.row += cell.rowSpan;
    }
    if (action === 'columnBefore' || action === 'columnAfter') {
        tableEdit.kind = 'insertColumn';
        if (action === 'columnAfter') tableEdit.column += cell.colSpan;
    }
    if (action === 'merge' && tableEdit.rows * tableEdit.columns < 2) {
        objects.error.textContent = 'Choose at least two cells to merge.';
        return null;
    }
    if (!authoring.sizeField.hidden) {
        if (!authoring.size.reportValidity()) return null;
        tableEdit.size = authoring.size.valueAsNumber;
    }
    if (!authoring.colorField.hidden) tableEdit.color = authoring.color.value.toUpperCase();
    return { tableEdit };
}

function objectProjection(layout, kind, tableParagraph) {
    if (tableParagraph == null) return layout?.picture?.canEdit === true ? layout.picture : null;
    for (const table of tableLayouts(layout?.table))
    for (const row of table.rows) {
        for (const cell of row.cells) {
            const paragraph = cell.paragraphs.find(candidate => candidate.tableParagraph === tableParagraph);
            if (!paragraph) continue;
            if (kind === 'picture') return paragraph.picture?.canEdit === true ? paragraph.picture : null;
            return paragraph.canEditText === true ? paragraph : null;
        }
    }
    return null;
}

function sameObjectLayout(layout, source) {
    if (source == null || reviewsBySource.has(source)) return false;
    const saved = savedRevision.layout?.blocks[source];
    return layout === saved || JSON.stringify(layout) === JSON.stringify(saved);
}

function objectValues(kind) {
    if (kind === 'text') return { text: objects.text.value };
    return { width: objects.width.value, height: objects.height.value, alt: objects.alt.value };
}

function objectChanged() {
    if (objectDraft.authoring) {
        if (objectDraft.kind === 'upload') return Boolean(authoring.file.files.length || authoring.alt.value);
        if (objectDraft.kind === 'layout') return Boolean(authoring.action.value);
        return authoring.rows.value !== '3' || authoring.columns.value !== '3';
    }
    const values = objectValues(objectDraft.kind);
    return Object.entries(objectDraft.initial).some(([field, initial]) => values[field] !== initial);
}

function updateObjectControls() {
    const { saving, stale, kind } = objectDraft;
    const action = authoring.action.value;
    const changed = objectChanged();
    const ready = kind === 'upload' ? Boolean(objectDraft.image)
        : kind === 'layout' ? Boolean(action)
            : kind === 'insertTable' || changed;
    objects.cancel.textContent = changed ? 'Discard changes' : 'Cancel';
    objects.cancel.disabled = saving;
    objects.apply.disabled = saving || stale || !ready || writeBlocked();
    objects.apply.textContent = kind === 'upload' || kind === 'insertTable' || kind === 'layout' && action === 'insertNested'
        ? 'Insert' : kind === 'layout' && action.startsWith('delete') ? 'Delete' : 'Apply';
    authoring.cellLayout.disabled = saving || changed || writeBlocked();
    for (const input of [authoring.action, authoring.file, authoring.rows, authoring.columns, authoring.size,
        authoring.color, authoring.alt]) input.disabled = Boolean(saving);
    for (const input of [objects.text, objects.width, objects.height, objects.alt]) input.readOnly = saving;
    objects.lock.disabled = saving;
    objects.progress.textContent = saving ? 'Saving changes…' : '';
    updateSaveStatus();
}

function openObjectEdit(node, target) {
    if (!canEdit || writeBlocked() || objectDraft || view.composing) return;
    const { key, layout } = node.attrs;
    const kind = target.dataset.objectEdit;
    const tableParagraph = target.hasAttribute('data-table-paragraph') ? Number(target.dataset.tableParagraph) : undefined;
    const source = sourceByKey.get(key);
    if (!sameObjectLayout(layout, source)) {
        showNotice('This object changed. Reopen the document before editing it.');
        return;
    }
    const object = objectProjection(layout, kind, tableParagraph);
    if (!object) return;
    const picture = kind === 'picture';
    authoring.tableFields.hidden = authoring.uploadFields.hidden = true;
    authoring.cellLayout.hidden = selectedTableCell?.key !== key;
    objects.text.readOnly = objects.alt.readOnly = false;
    objects.title.textContent = picture ? 'Picture properties' : 'Edit table text';
    objects.textFields.hidden = picture;
    objects.pictureFields.hidden = !picture;
    objects.width.disabled = objects.height.disabled = !picture;
    if (picture) {
        objects.width.value = formatDimension(object.width);
        objects.height.value = formatDimension(object.height);
        objects.lock.checked = true;
        objects.alt.value = object.alt ?? '';
    } else {
        objects.text.value = object.runs.map(run => run.text).join('');
    }
    objects.error.textContent = '';
    objects.status.textContent = '';
    objectDraft = { key, layout, kind, tableParagraph, initial: objectValues(kind),
        ratio: picture ? object.width / object.height : null, dimension: objects.width };
    updateReviewControls();
    updateObjectControls();
    objects.dialog.showModal();
    const input = picture ? objects.width : objects.text;
    input.focus();
    input.select();
}

function closeObjectEdit(key = objectDraft.key) {
    const { kind, tableParagraph, trigger, authoring: authored } = objectDraft;
    objectDraft = null;
    if (kind === 'upload') {
        authoring.file.value = '';
        clearPicturePreview();
    }
    objects.dialog.close();
    updateReviewControls();
    const block = reviewBlock(key);
    const dom = block && view.nodeDOM(block.pos);
    if (authored) {
        const focus = trigger?.isConnected && !trigger.disabled ? trigger : view.dom;
        focus.focus({ preventScroll: true });
        return;
    }
    const target = dom?.querySelector(`[data-object-edit="${kind}"]${tableParagraph == null
        ? ':not([data-table-paragraph])' : `[data-table-paragraph="${tableParagraph}"]`}`);
    (target ?? (dom?.tabIndex >= 0 ? dom : view.dom)).focus({ preventScroll: true });
}

function formatDimension(value) {
    // Five decimals round-trip a Word dimension measured in EMUs.
    return String(Number(value.toFixed(5)));
}

function lockPictureDimensions() {
    if (!objects.lock.checked || !objectDraft.dimension.validity.valid) return;
    const { dimension, ratio } = objectDraft;
    if (dimension === objects.width) objects.height.value = formatDimension(dimension.valueAsNumber / ratio);
    else objects.width.value = formatDimension(dimension.valueAsNumber * ratio);
}

async function submitObjectEdit() {
    const pending = objectDraft;
    if (!pending || objects.apply.disabled) return;
    const { key, kind, layout, tableParagraph } = pending;
    const change = pending.authoring ? authoringChange(pending) : objectValues(kind);
    if (!change) return;
    if (kind === 'picture') {
        // The server can preserve a dimension or description when omitted.
        // This leaves existing sizes below 1 pt available for alt-only edits.
        for (const field of ['width', 'height']) {
            if (change[field] === pending.initial[field]) delete change[field];
            else if (!objects[field].reportValidity()) return;
            else change[field] = objects[field].valueAsNumber;
        }
        if (change.alt.length > 256) {
            objects.error.textContent = 'Alternative text must be 256 characters or fewer.';
            objects.alt.focus();
            return;
        }
        if (change.alt === pending.initial.alt) delete change.alt;
    }
    pending.saving = true;
    objects.error.textContent = '';
    updateObjectControls();
    try {
        if (!await session.flush({ explicit: true })) {
            throw new Error(controls.noticeText.textContent || 'Save the pending document changes before trying again.');
        }
        const source = sourceByKey.get(key);
        const current = reviewBlock(key);
        if (pending.authoring) {
            if (dirty() || !objectEditsAvailable() || (key != null && !current) ||
                (source == null && savedRevision.paragraphs.length && key != null) ||
                (pending.target && (current?.block.attrs.layout !== pending.target.layout ||
                    !sameObjectLayout(pending.target.layout, source)))) {
                pending.stale = true;
                throw new Error('The insertion point or table changed. Reopen the document, then try again.');
            }
            const command = change.tableEdit ?? change.pictureInsert;
            command.source = source ?? -1;
            const data = await post(session, change);
            installServerRevision(data);
            clearTableCell();
            closeObjectEdit();
            objects.status.textContent = kind === 'upload' ? 'Picture inserted.'
                : kind === 'insertTable' || command.kind === 'insertNested' ? 'Table inserted.' : 'Table layout saved.';
            focusAuthoredBlock(pending, command, data);
            return;
        }
        // A text save can renumber source blocks. Resolve the saved source through
        // its editor key, then verify the object layout still matches the draft.
        if (dirty() || current?.block.attrs.layout !== layout || !sameObjectLayout(layout, source) ||
            !objectEditsAvailable()) {
            pending.stale = true;
            throw new Error('This object changed. Copy your draft, then reopen the document.');
        }
        const data = await post(session, { objectEdit: { source, tableParagraph, ...change } });
        installServerRevision(data);
        closeObjectEdit(keyForSource(source));
        objects.status.textContent = kind === 'text' ? 'Table text saved.' : 'Picture properties saved.';
    } catch (error) {
        if (error.status === 409) {
            saveFailure = { conflict: true };
            showNotice('The document changed on the server. Reopen the document to continue editing.');
            objects.error.textContent = pending.authoring
                ? 'The document changed on the server. Reopen the document before trying again.'
                : 'The document changed on the server. Copy your draft, then reopen the document.';
        } else {
            const message = error.status === 423 ? 'The document is locked. Close any active Word session and try again.'
                : session.recoveryMessage || error.message;
            if (session.recoveryMessage) showNotice();
            objects.error.textContent = message;
        }
    } finally {
        if (objectDraft === pending) {
            pending.saving = false;
            updateObjectControls();
            if (!objects.dialog.contains(document.activeElement)) objects.cancel.focus();
        }
    }
}

function focusAuthoredBlock(pending, command, data) {
    if (command.kind === 'deleteTable') return;
    const source = pending.kind === 'layout' ? command.source
        : command.source === -1 ? data.paragraphs.at(-1)?.source : command.source + 1;
    const block = reviewBlock(keyForSource(source));
    const dom = block && view.nodeDOM(block.pos);
    if (!dom) return;
    const original = pending.target;
    const tableIndex = command.tableIndex ?? 0;
    const gridCells = `[data-word-cell][data-table-index="${tableIndex}"]`;
    const cell = original && dom.querySelector(`${gridCells}[data-row="${original.row}"][data-column="${original.column}"]:not([inert] *)`);
    const nestedCell = command.kind === 'insertNested' && cell?.querySelector(':scope > .word-table:last-of-type [data-word-cell]');
    const target = nestedCell || cell || dom.querySelector(`${gridCells}:not([inert] *)`) ||
        dom.querySelector('[data-object-edit]:not([inert] *)') || dom;
    if (target.hasAttribute('tabindex')) target.focus();
}

for (const [control, kind] of [[authoring.insertTable, 'insertTable'], [authoring.insertPicture, 'upload'],
    [authoring.layout, 'layout']]) {
    control.addEventListener('click', () => openAuthoring(kind, control));
}
authoring.cellLayout.addEventListener('click', () => {
    if (authoring.cellLayout.disabled || !selectedTableCell) return;
    const target = selectedTableCell;
    showAuthoringDialog({ kind: 'layout', trigger: target.cell, target, key: target.key, authoring: true });
});
controls.editor.addEventListener('click', event => {
    if (!selectedTableCell || authoringCell(event.target)) return;
    clearTableCell();
    updateAuthoringToolbar();
}, true);
controls.editor.addEventListener('focusin', event => {
    if (!selectedTableCell || authoringCell(event.target)) return;
    clearTableCell();
    updateAuthoringToolbar();
}, true);
authoring.action.addEventListener('change', () => {
    if (!objectDraft?.authoring || objectDraft.saving) return;
    objects.error.textContent = '';
    updateAuthoringFields();
    updateObjectControls();
});
authoring.file.addEventListener('change', () => {
    if (objectDraft?.kind === 'upload' && !objectDraft.saving) void previewPicture();
});
objects.form.addEventListener('input', event => {
    if (!objectDraft || objectDraft.saving) return;
    if (objectDraft.authoring) {
        updateObjectControls();
        return;
    }
    if (event.target === objects.width || event.target === objects.height) {
        objectDraft.dimension = event.target;
        lockPictureDimensions();
    } else if (event.target === objects.lock) {
        lockPictureDimensions();
    }
    updateObjectControls();
});
objects.form.addEventListener('submit', event => {
    event.preventDefault();
    void submitObjectEdit();
});
objects.cancel.addEventListener('click', () => {
    if (objectDraft && !objectDraft.saving) closeObjectEdit();
});
objects.dialog.addEventListener('cancel', event => {
    event.preventDefault();
    if (!objectDraft || objectDraft.saving) return;
    if (objectChanged()) {
        if (!objects.error.textContent) objects.error.textContent = 'Choose Discard changes to close this draft.';
        objects.cancel.focus();
    } else {
        closeObjectEdit();
    }
});

async function submitReview(key, change, action, endKey) {
    if (reviewing || reconciling || objectDraft || !canReview || mode === 'viewing' || writeBlocked()) return;
    const card = action?.closest('.review-card');
    // Keep focus in the card while its action buttons are disabled.
    card?.focus({ preventScroll: true });
    const interaction = new AbortController();
    const stop = () => interaction.abort();
    const watch = { capture: true, signal: interaction.signal };
    document.addEventListener('focusin', stop, watch);
    document.addEventListener('pointerdown', stop, watch);
    window.addEventListener('blur', stop, { signal: interaction.signal });
    let saved;
    reviewing = true;
    updateReviewControls();
    try {
        if (!await session.flush()) return;
        const source = sourceByKey.get(key);
        const endSource = endKey === undefined ? undefined : sourceByKey.get(endKey);
        if (dirty() || source == null || !reviewBlock(draft?.key ?? key) || !canReview ||
            endKey !== undefined && endSource == null) {
            throw new Error('The paragraph changed. Check your edits before submitting.');
        }
        const decision = change.kind === 'accept' || change.kind === 'reject'
            ? reviewDecisionPosition(source, change.id) : undefined;
        const data = await post(session, { review: { ...change, source, endSource } });
        const suggestedIndex = inlineDraft() ? draft.index : null;
        if (draft) clearDraft();
        useRevision(data, decision);
        replaceSavedDocument(data.paragraphs, suggestedIndex === null ? undefined : doc => {
            const pos = doc.resolve(0).posAtIndex(Math.min(suggestedIndex, doc.childCount));
            return Selection.near(doc.resolve(pos));
        });
        autosaved = false;
        saveFailure = null;
        showNotice();
        updateDocumentDetails();
        review.status.textContent = 'Review saved.';
        saved = { decision, suggestedIndex };
    } catch (error) {
        const conflict = error.status === 409;
        if (conflict) saveFailure = { conflict: true };
        const message = error.status === 423 ? 'The document is locked. Close any active Word session and try again.' : error.message;
        const copyMessage = inlineDraft() ? `Copy the suggested ${suggestionLabel()} before reopening.` :
            draft ? 'Copy the review draft from its text field.' : '';
        if (session.recoveryMessage) showNotice(copyMessage);
        else showNotice([message, conflict ? copyMessage : ''].filter(Boolean).join(' '), { copy: inlineDraft() });
    } finally {
        reviewing = false;
        updateReviewControls();
        const keepFocus = !interaction.signal.aborted;
        stop();
        if (keepFocus && saved) {
            const focusPanel = saved.suggestedIndex === null && !review.panel.hidden;
            const nextCard = focusPanel && saved.decision && reviewCards.get(currentReviewItem);
            (nextCard || (focusPanel ? byId('review-heading') : view.dom)).focus({ preventScroll: true });
            if (nextCard) {
                nextCard.scrollIntoView?.({ block: 'nearest' });
                showReviewLocation(currentReviewItem);
            }
        } else if (keepFocus && card && !review.panel.hidden) {
            const source = sourceByKey.get(key);
            const retryCard = card.isConnected ? card : [...reviewCards].find(([item, candidate]) =>
                item.source === source && item.id === change.id && candidate.dataset.kind === card.dataset.kind)?.[1];
            const retry = retryCard?.querySelector(`[data-review-action="${change.kind}"]:enabled`);
            (retry ?? retryCard)?.focus({ preventScroll: true });
        }
    }
}

async function changeMode() {
    const next = review.mode.value;
    review.mode.value = mode;
    if (draft || objectDraft || reviewing || reconciling || mode === next) return;
    if (saving || dirty()) {
        reviewing = true;
        updateReviewControls();
        try {
            if (!await session.flush() || dirty()) return;
        } finally {
            reviewing = false;
            updateReviewControls();
        }
    }
    if ((next === 'editing' && !allowEditing) || (next === 'suggesting' && !canReview)) return;
    mode = next;
    if (mode === 'viewing') showPanel(false);
    renderReviews();
    updateReviewControls();
    updateDocumentDetails();
    if (!saveFailure) showNotice();
}

review.mode.addEventListener('change', changeMode);
review.toggle.addEventListener('click', () => {
    if (draft && !review.panel.hidden && draft.change.kind !== 'suggest') return focusDraft();
    showPanel(review.panel.hidden);
    if (!review.panel.hidden) byId('review-heading').focus({ preventScroll: true });
});
review.close.addEventListener('click', () => {
    showPanel(false);
    review.toggle.focus();
});
review.previous.addEventListener('click', () => navigateReview(-1, review.previous));
review.next.addEventListener('click', () => navigateReview(1, review.next));
review.comment.addEventListener('mousedown', event => event.preventDefault());
review.comment.addEventListener('click', addComment);
review.input.addEventListener('input', updateDraft);
review.form.addEventListener('submit', event => {
    event.preventDefault();
    if (!draft || review.submit.disabled) return;
    void submitReview(draft.key, { ...draft.change, text: review.input.value });
});
review.cancel.addEventListener('click', () => {
    clearDraft();
    if (!saveFailure) showNotice();
    byId('review-heading').focus();
});

function submitSuggestion() {
    if (!inlineDraft() || view.composing || suggestion.submit.disabled) return;
    const blocks = suggestedBlocks(view.state.doc);
    const text = suggestionText(blocks);
    if (draft.originals.length === 1 && blocks.length === 1) {
        void submitReview(draft.key, { kind: 'suggest', text });
        return;
    }
    const { start, oldEnd, newEnd } = suggestionRange(draft.initial, text);
    const first = suggestionPoint(draft.originals, start);
    const last = suggestionPoint(draft.originals, oldEnd);
    void submitReview(draft.originals[first.index].attrs.key, {
        kind: 'suggest', start: first.offset, end: last.offset,
        replacementParagraphs: text.slice(start, newEnd).split(suggestionSeparator),
    }, undefined, draft.originals[last.index].attrs.key);
}

function cancelSuggestion() {
    if (!inlineDraft() || reviewing || view.composing) return;
    clearDraft();
    if (!saveFailure && !session.recoveryMessage) showNotice();
    view.focus();
}

suggestion.submit.addEventListener('click', submitSuggestion);
suggestion.cancel.addEventListener('click', cancelSuggestion);

function suggestInput(editor, event) {
    if (!canSuggest() || !event.cancelable || event.isComposing || editor.composing) return false;
    const type = event.inputType;
    const state = editor.state;
    if (type === 'historyUndo' || type === 'historyRedo') {
        event.preventDefault();
        if (inlineDraft()) (type === 'historyUndo' ? undo : redo)(state, editor.dispatch);
        return true;
    }
    if (type === 'deleteContentBackward' || type === 'deleteContentForward') {
        if (!nativeFormattingTargetIsProtected() && !suggestDelete(editor, type === 'deleteContentBackward')) return false;
        event.preventDefault();
        return true;
    }
    const selected = suggestSelection(state, state.selection);
    if (type.startsWith('format') || !selected) {
        event.preventDefault();
        if (!type.startsWith('format')) showSuggestionNotice();
        return true;
    }
    let lines;
    if (type === 'insertParagraph') lines = ['', ''];
    else if (type === 'insertLineBreak') lines = ['\n'];
    else if (selected.index !== selected.last) {
        if (type.startsWith('delete')) lines = [''];
        else if (type.startsWith('insert') && event.data != null) lines = event.data.replace(/\r\n?/g, '\n').split('\n');
    }
    if (lines) {
        event.preventDefault();
        replaceSuggestion(editor, lines);
        return true;
    }
    return false;
}

function suggestDelete(editor, backward) {
    const { state } = editor;
    const { $from, $to, empty } = state.selection;
    if (!empty && !$from.sameParent($to)) {
        replaceSuggestion(editor, ['']);
        return true;
    }
    if (!empty || !$from.parent.isTextblock ||
        $from.parentOffset !== (backward ? 0 : $from.parent.content.size)) return false;
    const boundary = state.doc.resolve(backward ? $from.before() : $from.after());
    const { nodeBefore, nodeAfter } = boundary;
    if (!nodeBefore || !nodeAfter) return false;
    if (!nodeBefore.isTextblock || !nodeAfter.isTextblock) {
        showSuggestionNotice();
        return true;
    }
    replaceSuggestion(editor, [''], TextSelection.create(state.doc, boundary.pos - 1, boundary.pos + 1));
    return true;
}

function showSuggestionNotice() {
    if (writeBlocked()) return;
    review.status.textContent = inlineDraft() ? 'Submit or cancel this suggestion before editing outside its paragraphs.'
        : 'To suggest a change, select text in consecutive editable paragraphs.';
    showNotice(review.status.textContent);
}

// Review text is never an autosave. Intercept Back before the session's
// navigation handler, and warn on external navigation during a draft or POST.
document.querySelector('.library-link').addEventListener('click', event => {
    if (!draft && !reviewing && !objectDraft) return;
    event.preventDefault();
    if (draft) focusDraft();
}, true);
function warnAboutDraft(event) {
    if (objectDraft && !objectDraft.saving && !objectChanged()) return;
    event.preventDefault();
    event.returnValue = 'Unsaved changes';
}

function mountEditor(doc) {
    byId('suggest-help').textContent =
        'Edit text in consecutive editable paragraphs. Submit with Ctrl or ⌘ + Enter. Cancel with Esc.';
    const editorHistory = history();
    const joinBackward = joinParagraphs('backward');
    const joinForward = joinParagraphs('forward');
    const inputCommands = {
        insertParagraph: enterParagraph, insertLineBreak, historyUndo: undo, historyRedo: redo,
        deleteContentBackward: joinBackward, deleteContentForward: joinForward,
    };
    const shortcuts = keymap({
        Enter: enterParagraph,
        'Shift-Enter': insertLineBreak,
        Backspace: joinBackward,
        Delete: joinForward,
        'Mod-b': markCommand('bold'),
        'Mod-i': markCommand('italic'),
        'Mod-u': markCommand('underline'),
        'Mod-Space': clearFormatting,
        'Shift-Mod-l': listCommand('bullet'),
        'Shift-Mod-8': listCommand('bullet'),
        'Shift-Mod-7': listCommand('ordered'),
        'Mod-z': undo,
        'Shift-Mod-z': redo,
        'Mod-y': redo,
    });
    view = new EditorView(controls.editor, {
        state: EditorState.create({
            doc,
            plugins: [documentGuard(), editorHistory, searchPlugin(), new Plugin({
                props: { decorations: state => searchKey.getState(state).markers },
            }), pagePlugin(() => savedRevision.layout?.page),
                shortcuts, keymap(baseKeymap)],
            selection: Selection.atStart(doc),
        }),
        editable: editorIsEditable,
        decorations: reviewDecorations,
        ...editorScrollInsets(),
        attributes: () => ({
            'aria-label': 'Document text', 'aria-multiline': 'true', 'aria-readonly': String(!editorIsEditable()),
            'aria-describedby': mode === 'suggesting' ? 'suggest-help' : 'editor-help', role: 'textbox', tabindex: '0',
        }),
        clipboardTextParser: plainClipboard,
        transformPasted(slice, _, plain) {
            if (plain) plainPastes.add(slice);
            return slice;
        },
        handlePaste: pasteContent,
        handleKeyDown(editor, event) {
            if (mode !== 'suggesting' || event.isComposing || editor.composing) return false;
            if (event.key === 'Enter') {
                if (event.ctrlKey || event.metaKey) submitSuggestion();
                else if (canSuggest()) replaceSuggestion(editor, event.shiftKey ? ['\n'] : ['', '']);
                return true;
            }
            if (canSuggest() && (event.key === 'Backspace' || event.key === 'Delete') &&
                suggestDelete(editor, event.key === 'Backspace')) return true;
            if (!inlineDraft() && (event.ctrlKey || event.metaKey) && /^[zy]$/i.test(event.key)) return true;
            return false;
        },
        handleDOMEvents: {
            // ProseMirror cannot represent text positions inside a protected block.
            copy: () => Boolean(nativeProtectedSelection()),
            drop: (_, event) => { event.preventDefault(); return true; },
            beforeinput(editor, event) {
                if (mode === 'suggesting') return suggestInput(editor, event);
                if (!canEdit || !event.cancelable || event.isComposing || editor.composing) return false;
                if (!Object.hasOwn(inputCommands, event.inputType)) return false;
                const handled = inputCommands[event.inputType](editor.state, editor.dispatch, editor);
                if (handled) event.preventDefault();
                return handled;
            },
            compositionend() {
                queueMicrotask(() => { if (inlineDraft()) updateDraft(); });
                return false;
            },
        },
        dispatchTransaction(transaction) {
            if (mode === 'suggesting' && transaction.docChanged) {
                const originalState = view.state;
                const target = suggestionTarget(transaction, originalState);
                if (!target) {
                    showSuggestionNotice();
                    return;
                }
                const starting = !inlineDraft();
                let state = originalState;
                if (starting) {
                    const { index, original } = target;
                    draft = { key: original[0].attrs.key, change: { kind: 'suggest' }, index, originals: original,
                        initial: suggestionText(original), originalState };
                    // Give the draft its own undo history. Cancel restores the original editor state.
                    state = state.reconfigure({ plugins: state.plugins.filter(plugin => plugin !== editorHistory) })
                        .reconfigure({ plugins: state.plugins });
                    suggestion.actions.hidden = false;
                }
                view.updateState(state.apply(transaction));
                showNotice();
                if (starting) updateReviewControls();
                else updateDraft();
                updateFindControls();
                return;
            }
            const previous = view.state;
            const { state, transactions } = previous.applyTransaction(transaction);
            const edit = paragraphEdit(transactions);
            if (edit) mapReviewDecorations(previous.doc, state.doc, transactions);
            view.updateState(state);
            if (transaction.docChanged && !transactions.length) showProtectedNotice();
            if (transactions.some(tr => tr.docChanged)) {
                if (!saveFailure?.conflict) {
                    saveFailure = null;
                    showNotice();
                }
                updateDocumentDetails(previous.doc, edit);
                updateSaveStatus();
                if (!saveFailure) session.changed();
            }
            updateToolbar();
            if (searchKey.getState(state).query || transaction.getMeta(searchKey)) updateFindControls();
        },
    });
}

async function load() {
    if (loading || view) return;
    loading = true;
    setStatus('loading', 'Loading…');
    showNotice();
    controls.loading.hidden = false;
    try {
        const data = await request();
        useRevision(data);
        baseline = makeDocument(data.paragraphs);
        controls.workspace.hidden = false;
        if (reviewsBySource.size && !window.matchMedia('(max-width: 970px)').matches) showPanel(true);
        updateReviewControls();
        mountEditor(baseline);
        updateDocumentDetails();
        updateToolbar();
        updateFindControls();
        updateSaveStatus();
        if (data.presenceScope) {
            session.collaborate({
                snapshot: () => savedRevision,
                busy: () => Boolean(draft || objectDraft || saving || reviewing || reconciling || writeBlocked() ||
                    view.composing || view.dragging || (canEdit && view.state.storedMarks) ||
                    controls.tools.querySelector('[role="combobox"][aria-expanded="true"]')),
                load: signal => request({ signal }),
                install: installServerRevision,
            });
        }
    } catch (error) {
        controls.workspace.hidden = true;
        setStatus('error', 'Could not open');
        showNotice(error.message, { retry: true });
    } finally {
        loading = false;
        controls.loading.hidden = true;
    }
}

function bindCommand(button, command) {
    button.addEventListener('click', event => {
        command();
        if (event.detail > 0 || button.disabled) view.focus();
    });
}

controls.tools.addEventListener('mousedown', event => {
    if (event.button === 0 && event.target.closest('button')) event.preventDefault();
});
bindCommand(controls.undo, () => undo(view.state, view.dispatch, view));
bindCommand(controls.redo, () => redo(view.state, view.dispatch, view));
bindCommand(controls.clear, () => clearFormatting(view.state, view.dispatch));
bindCommand(controls.bullet, () => listCommand('bullet')(view.state, view.dispatch));
bindCommand(controls.ordered, () => listCommand('ordered')(view.state, view.dispatch));
for (const button of controls.marks) bindCommand(button, () => markCommand(button.dataset.mark)(view.state, view.dispatch));
for (const button of controls.alignments) bindCommand(button, () => changeParagraph('align', button.dataset.align));

// Keep focus on the combobox while ProseMirror holds the document selection.
function toolbarPicker(trigger, apply, columns = 1) {
    const list = byId(trigger.getAttribute('aria-controls'));
    const options = [...list.children];
    let active;

    function setSelected(matches) {
        const selected = options.find(matches);
        for (const option of options) option.setAttribute('aria-selected', String(option === selected));
        if (trigger.disabled) close();
        return selected;
    }

    function activate(option) {
        active?.classList.remove('highlighted');
        active = option;
        option.classList.add('highlighted');
        trigger.setAttribute('aria-activedescendant', option.id);
        option.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
    }

    function position() {
        if (list.hidden) return;
        // Fixed positioning keeps the popup outside the scrolling toolbar's clip.
        const { left, bottom, top } = trigger.getBoundingClientRect();
        const below = window.innerHeight - bottom - 13;
        const above = top - 13;
        const flip = list.scrollHeight > below && above > below;
        list.style.left = `${Math.max(8, Math.min(left, window.innerWidth - list.offsetWidth - 8))}px`;
        list.style.top = flip ? '' : `${bottom + 5}px`;
        list.style.bottom = flip ? `${window.innerHeight - top + 5}px` : '';
        list.style.maxHeight = `${Math.max(0, flip ? above : below)}px`;
    }

    function open() {
        if (trigger.disabled) return;
        trigger.focus();
        list.hidden = false;
        trigger.setAttribute('aria-expanded', 'true');
        position();
        activate(list.querySelector('[aria-selected="true"]') ?? options[0]);
    }

    function close() {
        list.hidden = true;
        trigger.setAttribute('aria-expanded', 'false');
        trigger.removeAttribute('aria-activedescendant');
    }

    function choose(option) {
        if (trigger.disabled) return;
        close();
        apply(option);
        view.focus();
    }

    const steps = { ArrowDown: columns, ArrowUp: -columns };
    if (columns > 1) Object.assign(steps, { ArrowRight: 1, ArrowLeft: -1 });
    trigger.addEventListener('click', () => list.hidden ? open() : close());
    trigger.addEventListener('keydown', event => {
        if (event.isComposing || event.ctrlKey || event.metaKey || trigger.disabled) return;
        const { key } = event;
        if (key === 'Escape' && !list.hidden) {
            close();
            event.stopPropagation();
        } else if (key === 'Enter' || key === ' ') {
            if (list.hidden) open();
            else choose(active);
        } else if (key === 'Home' || key === 'End' || Object.hasOwn(steps, key)) {
            const opening = list.hidden;
            if (opening) open();
            if (key === 'Home') activate(options[0]);
            else if (key === 'End') activate(options.at(-1));
            else if (!opening) {
                const index = Math.max(0, Math.min(options.length - 1, options.indexOf(active) + steps[key]));
                activate(options[index]);
            }
        } else {
            return;
        }
        event.preventDefault();
    });
    list.addEventListener('mousedown', event => event.preventDefault());
    list.addEventListener('click', event => {
        const option = event.target.closest('[role="option"]');
        if (option && !list.hidden) choose(option);
    });
    function dismiss(event) {
        if (!list.hidden && !trigger.contains(event.target) && !list.contains(event.target)) close();
    }
    document.addEventListener('pointerdown', dismiss, true);
    document.addEventListener('focusin', dismiss);
    controls.tools.addEventListener('scroll', position);
    window.addEventListener('resize', position);
    return { setSelected };
}

const stylePicker = toolbarPicker(controls.style, option => changeParagraph('style', option.dataset.style));
const highlightPicker = toolbarPicker(controls.highlight, option => {
    formatCommand({ highlight: option.dataset.highlight })(view.state, view.dispatch);
}, 4);
const spacingPicker = toolbarPicker(controls.spacing, option => changeParagraph('lineSpacing', Number(option.dataset.spacing)));
const styleName = byId('style-name');
const spacingValue = byId('spacing-value');
for (const swatch of byId('highlight-options').querySelectorAll('.highlight-swatch')) {
    swatch.style.setProperty('--swatch-color', highlightColors[swatch.dataset.highlight]);
}

function updateStyle(style) {
    const selected = stylePicker.setSelected(option => option.dataset.style === style);
    const name = selected?.textContent ?? 'Mixed styles';
    if (styleName.textContent !== name) styleName.textContent = name;
}

for (const name of typography) {
    const control = controls[name];
    control.addEventListener('change', () => {
        const value = control.value ? (name === 'size' ? Number(control.value) : control.value) : null;
        const { state } = view;
        formatCommand({ [name]: value })(state, view.dispatch);
        // Resetting a selection of different inherited sizes changes no marks.
        if (state === view.state) updateToolbar();
    });
}
function updateNativeFormattingTarget() {
    if (!view) return;
    const protectedTarget = nativeFormattingTargetIsProtected();
    if (protectedTarget === nativeFormattingTargetProtected) return;
    nativeFormattingTargetProtected = protectedTarget;
    updateToolbar();
}
document.addEventListener('selectionchange', updateNativeFormattingTarget);
document.addEventListener('focusin', updateNativeFormattingTarget);
controls.findToggle.addEventListener('click', () => {
    if (controls.findPanel.hidden) openFind();
    else closeFind();
});
controls.findText.addEventListener('input', () => {
    dispatchSearch({ query: controls.findText.value, from: view.state.selection.from });
});
controls.findPrev.addEventListener('click', () => dispatchSearch({ direction: -1 }));
controls.findNext.addEventListener('click', () => dispatchSearch({ direction: 1 }));
controls.replaceOne.addEventListener('click', () => replaceMatches(false));
controls.replaceAll.addEventListener('click', () => replaceMatches(true));
controls.findClose.addEventListener('click', closeFind);
controls.editor.addEventListener('mousedown', event => {
    if (!view || event.button !== 0 || event.shiftKey ||
        (event.target !== controls.editor && event.target !== view.dom)) return;
    event.preventDefault();
    const coords = view.posAtCoords({ left: event.clientX, top: event.clientY });
    const doc = view.state.doc;
    const selection = coords ? Selection.near(doc.resolve(coords.pos)) : Selection.atEnd(doc);
    view.dispatch(view.state.tr.setSelection(selection));
    view.focus();
}, { capture: true });
controls.save.addEventListener('click', () => { view.focus(); void session.flush({ explicit: true }); });
controls.retry.addEventListener('click', load);
controls.copy.addEventListener('click', async () => {
    const lines = [];
    const isSuggestion = inlineDraft();
    const label = isSuggestion && suggestionLabel();
    if (isSuggestion) lines.push(...suggestedBlocks(view.state.doc).map(block => block.textContent));
    else view.state.doc.forEach(block => lines.push(blockText(block)));
    try {
        await navigator.clipboard.writeText(lines.join('\n'));
        const message = isSuggestion ? `Suggested ${label} copied.` : 'Document text copied.';
        showNotice(message + (saveFailure?.conflict ? ' Reload the page to continue editing.' : ''), { copy: true });
    } catch {
        showNotice('Clipboard access is unavailable. Select the text in the document and copy it manually.', { copy: true });
    }
});
document.addEventListener('keydown', event => {
    if (!view || objects.dialog.open || event.isComposing) return;
    const key = event.key.toLowerCase();
    const shortcut = (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey;
    if (key === 'escape' && inlineDraft() && view.dom.contains(event.target) && !view.composing) {
        event.preventDefault();
        cancelSuggestion();
    } else if ((event.ctrlKey || event.metaKey) && event.altKey && key === 'm') {
        event.preventDefault();
        addComment();
    } else if (shortcut && (key === 'f' || key === 'h')) {
        event.preventDefault();
        openFind(key === 'h');
    } else if (shortcut && key === 's') {
        event.preventDefault();
        if (draft) focusDraft();
        else if (canEdit) void session.flush({ explicit: true });
    } else if (key === 'escape' && review.panel.contains(event.target) && !draft) {
        event.preventDefault();
        review.close.click();
    } else if (!controls.findPanel.hidden && key === 'escape') {
        event.preventDefault();
        closeFind();
    } else if (!controls.findPanel.hidden && (key === 'f3' || (key === 'enter' && event.target === controls.findText))) {
        event.preventDefault();
        dispatchSearch({ direction: event.shiftKey ? -1 : 1 });
    } else if (!controls.findPanel.hidden && key === 'enter' && event.target === controls.replaceText) {
        event.preventDefault();
        replaceMatches(false);
    } else if (event.altKey && event.key === 'F10' && controls.editor.contains(event.target)) {
        const tool = mode === 'editing' ? controls.tools.querySelector('button:enabled, select:enabled') : review.toggle;
        if (tool) {
            event.preventDefault();
            tool.focus();
        }
    } else if (event.key === 'Escape' && controls.tools.contains(event.target)) {
        event.preventDefault();
        view.focus();
    }
});
if (window.matchMedia('(max-width: 700px)').matches) controls.outline.open = false;
const chrome = byId('editor-chrome');
function editorScrollInsets() {
    const top = chrome.offsetHeight + 10;
    return {
        scrollThreshold: { top, bottom: 8, left: 0, right: 0 },
        scrollMargin: { top, bottom: 12, left: 5, right: 5 },
    };
}
new ResizeObserver(() => {
    document.documentElement.style.setProperty('--chrome-height', `${chrome.offsetHeight}px`);
    view?.setProps(editorScrollInsets());
}).observe(chrome);
void load();
