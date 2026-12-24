import { chartDOM } from './word-charts.js';
import { contentsIndent, contentsPageNumbers, paragraphBreakBefore, paragraphStyle, setPageSize, pagePlugin, retainTableBreaks } from './word-layout.js';
import { atTextareaLineBoundary, editablePictureDOM, styleCellEditor, tableDOM, tableLayouts } from './word-tables.js';
import {
    baseKeymap, closeHistory, Decoration, DecorationSet, DOMSerializer, EditorState, EditorView, Fragment,
    history, keymap, Plugin, PluginKey, redo, redoDepth, Schema, Selection, Slice, TextSelection,
    toggleMark, undo, undoDepth,
} from './word-engine.js';

const MAX_REQUEST_BYTES = 2 * 1024 * 1024;
const objectMenuId = 'word-object-menu';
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
const styleMarks = [...typography, 'highlight'];
const verticalTags = { superscript: 'sup', subscript: 'sub' };
const valueMarks = [...styleMarks, 'verticalAlign', 'link'];
const runFields = [...markNames, ...valueMarks];
// Clearing direct formatting keeps link targets. Pasting never imports them.
const formatting = runFields.filter(name => name !== 'link');
const isHeading = style => /^heading[1-3]$/.test(style);
const maxContentsRows = 256;
const maxReferenceText = 2048;
const referenceTitles = { entry: 'Edit contents entry', caption: 'Edit figure caption' };
const colorPattern = /^#[0-9a-f]{6}$/i;
const validSpacing = value => Number.isFinite(value) && value > 0;
const pointSpacingRules = new Set(['exact', 'atLeast']);
const paragraphMeasures = { beforeTwips: 'before', afterTwips: 'after', leftTwips: 'left', rightTwips: 'right' };
const settingLocks = { beforeTwips: 1, afterTwips: 2, leftTwips: 4, rightTwips: 8, pageBreakBefore: 16, line: 32 };
const settingNames = Object.keys(settingLocks).filter(name => name !== 'line');
const minTwips = -2147483648;
const maxTwips = 2147483647;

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

function validParagraphSettings(settings) {
    if (settings == null) return true;
    return typeof settings === 'object' && !Array.isArray(settings) &&
        Object.keys(paragraphMeasures).every(name => {
            const value = settings[name];
            const min = name === 'beforeTwips' || name === 'afterTwips' ? 0 : minTwips;
            return value == null || Number.isInteger(value) && value >= min && value <= maxTwips;
        }) && (settings.pageBreakBefore == null || typeof settings.pageBreakBefore === 'boolean');
}

function directParagraphSettings(settings) {
    const values = settingNames.filter(name => settings?.[name] != null);
    return values.length ? Object.fromEntries(values.map(name => [name, settings[name]])) : null;
}

function sameParagraphSettings(a, b) {
    return settingNames.every(name => (a?.[name] ?? null) === (b?.[name] ?? null));
}

function paragraphGeometry({ layout, settings }) {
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

function validLink(value) {
    if (typeof value !== 'string' || value.length > 4096 || !/^https?:\/\/[^/?#]/i.test(value) ||
        /^https?:\/\/[^/?#]*@/i.test(value) || /[\s\\\p{Cc}<>"{}|^]|%(?![0-9a-f]{2})/iu.test(value)) return false;
    try {
        return Boolean(new URL(value).hostname);
    } catch {
        return false;
    }
}

function runStyle(name, value) {
    if (name === 'font') return `font-family:${JSON.stringify(value)}`;
    if (name === 'size') return `font-size:${value}pt`;
    if (name === 'highlight') return highlightColors[value] ? `background-color:${highlightColors[value]}` : null;
    return `color:${value}`;
}

function blockDOM(attrs) {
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
        point(note.offset).markers.push(['sup', { 'aria-label': 'Footnote ' + note.number }, String(note.number)]);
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
        children.push(['span', { class: 'word-footnote', role: 'note', 'aria-label': 'Footnote ' + note.number },
            note.number + '. ' + note.text]);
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

const schema = new Schema({
    nodes: {
        doc: { content: '(paragraph | protected)+' },
        paragraph: {
            attrs: {
                key: { default: null }, style: { default: 'normal' }, align: { default: 'left' },
                list: { default: null },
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

const byId = id => document.getElementById(id);
const controls = {
    name: byId('document-name'), status: byId('save-status'), save: byId('save'), tools: byId('tools'),
    undo: byId('undo'), redo: byId('redo'), style: byId('word-style-expand'),
    font: byId('font-family'), size: byId('font-size'), color: byId('text-color'),
    highlight: byId('text-highlight'), spacing: byId('line-spacing'),
    increaseIndent: byId('increase-indent'), decreaseIndent: byId('decrease-indent'), pageBreak: byId('insert-page-break'),
    painter: byId('format-painter'), painterHint: byId('format-painter-hint'),
    clear: byId('clear-format'), bullet: byId('bullet-list'), ordered: byId('ordered-list'),
    findToggle: byId('find-toggle'), findPanel: byId('find-panel'), findText: byId('find-text'),
    replaceText: byId('replace-text'), findPrev: byId('find-prev'), findNext: byId('find-next'),
    replaceOne: byId('replace-one'), replaceAll: byId('replace-all'), findClose: byId('find-close'),
    findCount: byId('find-count'),
    marks: [...document.querySelectorAll('.tools [data-mark]')],
    scripts: Object.keys(verticalTags).map(byId), link: byId('word-link'),
    alignments: [...document.querySelectorAll('.tools [data-align]')],
    loading: byId('loading-message'), workspace: byId('workspace'), editor: byId('editor'),
    outline: byId('outline'), outlineItems: byId('outline-items'), outlineEmpty: byId('outline-empty'),
    wordCount: byId('word-count'),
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
const editorHistory = history();
const serverUndo = [];
const serverRedo = [];
let excludedRedo = 0;
let peerRefreshPending = false;
let canEdit = false;
let allowEditing = false;
let editingModeAvailable = false;
let canReview = false;
let mode;
let reviewsBySource = new Map();
let reviewFilter = 'changes';
let reviewLists = { changes: [], open: [], all: [] };
let reviewRepliesByThread = new Map();
let reviewThreadByReply = new Map();
let reviewCards = new Map();
let currentReviewItem;
let draft;
let commentDraft;
let reviewing = false;
const review = {
    mode: byId('review-mode'), toggle: byId('review-toggle'), count: byId('review-count'),
    panel: byId('review-panel'), close: byId('review-close'), items: byId('review-items'),
    navigation: byId('review-navigation'), filter: byId('review-filter'), summary: byId('review-summary'),
    draftNote: byId('review-draft-note'),
    context: byId('review-context'),
    previous: byId('review-previous'), next: byId('review-next'), position: byId('review-position'),
    comment: byId('add-comment'), form: byId('review-form'), input: byId('review-text'),
    submit: byId('review-submit'), cancel: byId('review-cancel'), status: byId('review-status'),
};
const toolstrip = controls.tools.querySelector('.editor-toolstrip');
const suggestion = {
    actions: byId('suggest-actions'), submit: byId('suggest-submit'), cancel: byId('suggest-cancel'),
};
const objects = {
    dialog: byId('object-dialog'), form: byId('object-form'), title: byId('object-title'),
    pictureFields: byId('object-picture-fields'),
    name: byId('object-name'), alignment: byId('object-alignment'),
    remove: byId('word-picture-remove'), question: byId('word-picture-question'), confirmRemove: byId('word-picture-confirm'),
    width: byId('object-width'), height: byId('object-height'), lock: byId('object-lock'), alt: byId('object-alt'),
    error: byId('object-error'), progress: byId('object-progress'), status: byId('object-edit-status'),
    apply: byId('object-apply'), cancel: byId('object-cancel'),
};
const pageSetup = {
    button: byId('word-page-setup'), fields: byId('word-page-fields'),
    storyStatus: byId('word-story-status'),
    size: byId('word-page-size'), orientation: byId('word-page-orientation'), margins: byId('word-page-margins'),
};
const references = {
    options: byId('word-contents-options'),
    button: byId('word-contents'), fields: byId('word-reference-fields'), help: byId('word-reference-help'),
    label: byId('word-reference-label'), text: byId('word-reference-text'), entry: byId('word-reference-entry'),
    target: byId('word-reference-target'), page: byId('word-reference-page'), sync: byId('word-reference-sync'),
    manage: byId('word-reference-manage'), manager: byId('word-contents-manager'), rows: byId('word-contents-rows'),
    refresh: byId('word-contents-refresh'), pages: byId('word-contents-pages'), heading: byId('word-contents-heading'),
    append: byId('word-contents-append'), summary: byId('word-contents-summary'),
};
const captionEdit = {
    editor: byId('word-caption-edit'), prefix: byId('word-caption-prefix'), text: byId('word-caption-text'),
    number: byId('word-caption-number'), error: byId('word-caption-error'),
};
const pageFields = ['width', 'height', 'top', 'right', 'bottom', 'left'];
const pageInputs = Object.fromEntries(pageFields.map(field => [field, byId('word-page-' + field)]));
const pageStories = { headerText: byId('word-page-header'), footerText: byId('word-page-footer') };
const pageDistances = { headerDistance: byId('word-page-header-distance'), footerDistance: byId('word-page-footer-distance') };
const pageOptions = {
    ...pageStories, ...pageDistances,
    differentFirstPage: byId('word-page-different-first'), footerPageNumbering: byId('word-page-footer-numbering'),
};
const pageOptionLabels = {
    headerText: 'Header', footerText: 'Footer', headerDistance: 'Header from top', footerDistance: 'Footer from bottom',
    differentFirstPage: 'Different first page', footerPageNumbering: 'Footer page numbers',
};
const paperSizes = { letter: [612, 792], a4: [595.3, 841.9] };
const marginPresets = {
    normal: { top: 72, right: 72, bottom: 72, left: 72 },
    narrow: { top: 36, right: 36, bottom: 36, left: 36 },
    wide: { top: 72, right: 144, bottom: 72, left: 144 },
};
const cellEdit = {
    form: byId('word-cell-edit'), input: byId('word-cell-text'), actions: byId('word-cell-actions'),
    apply: byId('word-cell-apply'), cancel: byId('word-cell-cancel'),
    error: byId('word-cell-error'), progress: byId('word-cell-progress'), layout: byId('word-cell-edit-layout'),
};
const cellLabel = cellEdit.input.getAttribute('aria-label');
const authoring = {
    insertTable: byId('word-insert-table'), insertPicture: byId('word-insert-picture'),
    layout: byId('word-table-layout'), cellLayout: byId('word-cell-layout'),
    tableFields: byId('word-table-fields'), context: byId('word-table-context'),
    palette: byId('word-table-actions'), back: byId('word-table-actions-back'),
    grid: byId('word-table-grid'), rows: byId('word-table-rows'), columns: byId('word-table-columns'),
    sizeField: byId('word-table-size-field'), sizeLabel: byId('word-table-size-label'), size: byId('word-table-size'),
    colorField: byId('word-table-color-field'), colorLabel: byId('word-table-color-label'), color: byId('word-table-color'),
    rowSetting: byId('word-table-row-setting'), rowLabel: byId('word-table-row-label'),
    tableAlign: byId('word-table-align'), cellVerticalAlign: byId('word-table-cell-align'),
    margins: byId('word-table-margins'),
    help: byId('word-table-action-help'),
    uploadFields: byId('word-upload-fields'), file: byId('word-picture-file'),
    fileLabel: byId('word-picture-file-label'), resetPicture: byId('word-picture-reset'),
    replacementHelp: byId('word-picture-replacement-help'),
    preview: byId('word-picture-preview'), image: byId('word-picture-image'), frame: byId('word-picture-frame'),
    resize: byId('word-picture-resize'), pictureSize: byId('word-picture-size'),
    altField: byId('word-picture-alt-field'), alt: byId('word-picture-alt'),
};
const tableActions = new Map(Array.from(authoring.palette.querySelectorAll('[data-table-action]'),
    button => [button.dataset.tableAction, button]));
const cellMargins = Object.fromEntries(['top', 'bottom', 'left', 'right'].map(side =>
    [side, byId('word-table-margin-' + side)]));
const tableProperties = new Set(['rowHeader', 'rowCantSplit', 'tableAlign', 'cellVerticalAlign', 'cellMargins']);
const tableStructureActions = ['rowBefore', 'rowAfter', 'columnBefore', 'columnAfter', 'deleteRow', 'deleteColumn', 'split'];
let selectedTableCell;
let objectDraft;
let loading = false;
let saving = false;
let reconciling = false;
let autosaved = false;
let saveFailure;
let headings = [];
let currentHeading;
const protectedHeadings = new WeakMap();
let documentDetails;
let dirtyBaseline;
let dirtySnapshots = new WeakMap();
let nativeFormattingTargetProtected = false;
let recoveryParagraphs;
let uncertainDocument;
const session = window.CellBridgeSession({
    dirty, save, recovery: recoveryReport,
    downloadVersion: () => !reviewing && !draft && !commentDraft && !objectDraft && savedRevision?.version,
});
document.addEventListener('editorsaveavailabilitychange', () => {
    if (!view) return;
    updateSaveStatus();
    updateObjectRecovery();
});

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
    const settings = directParagraphSettings({ ...attrs.settings, pageBreakBefore: null });
    return { ...attrs, key: ++nextKey, style, layout: null, settings, settingLocks: 0, splitFromKey: null };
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
    return Object.fromEntries(runFields.map(name => {
        const mark = schema.marks[name].isInSet(marks);
        return [name, markNames.includes(name) ? Boolean(mark) : mark?.attrs.value ?? null];
    }));
}

function sourceRunFor(marks, key, sources) {
    let origin = schema.marks.origin.isInSet(marks)?.attrs;
    // A formatting split inherits its original Word run until the new run has been saved.
    while (origin && origin.key === key) {
        if (sources.has(origin.id)) return sources.get(origin.id);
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
        (run.verticalAlign == null || typeof run.verticalAlign === 'string' && Object.hasOwn(verticalTags, run.verticalAlign)) &&
        (run.link == null || validLink(run.link)) &&
        (run.sourceRun == null || (Number.isSafeInteger(run.sourceRun) && run.sourceRun >= 0));
}

function parseResponse(data) {
    if (!data || typeof data.name !== 'string' || typeof data.canEdit !== 'boolean' ||
        typeof data.csrfToken !== 'string' || (typeof data.version !== 'string' && !Number.isSafeInteger(data.version)) ||
        (data.history != null && (typeof data.history !== 'string' || !data.history)) ||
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
            !validParagraphSettings(paragraph.settings) ||
            (paragraph.settingLocks != null && (!Number.isInteger(paragraph.settingLocks) ||
                paragraph.settingLocks < 0 || paragraph.settingLocks > 63)) ||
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

function runContent(runs, key, sources) {
    return runs.filter(run => run.text.length).map(run => {
        const origin = originMark(key);
        if (run.sourceRun != null) sources?.set(origin.attrs.id, run.sourceRun);
        return schema.text(run.text, [...runMarks(run), origin]);
    });
}

function serializeRuns(block, saved, sources) {
    const savedRuns = new Map(saved?.runs.map(run => [run.sourceRun, run]));
    const runs = [];
    block.forEach(run => {
        const sourceRun = sourceRunFor(run.marks, block.attrs.key, sources);
        const { highlight, ...format } = runFormat(run.marks);
        const entry = { text: run.text, ...format, sourceRun };
        const original = savedRuns.get(sourceRun);
        // Send an explicit null when clearing a saved mark, including on Undo.
        if (entry.link === null && original?.link == null) delete entry.link;
        if (entry.verticalAlign === null && original?.verticalAlign == null) delete entry.verticalAlign;
        // Undo can remove a direct highlight after it has already been saved.
        if (highlight !== null) entry.highlight = highlight;
        else if (sourceRun !== null && original?.highlight != null) entry.highlight = 'inherit';
        runs.push(entry);
    });
    return runs;
}

function makeDocument(paragraphs, layout = savedRevision.layout) {
    const nodes = paragraphs.map(paragraph => {
        const { source, style, align, runs, readOnly, list = null, readOnlyReason = null } = paragraph;
        const key = ++nextKey;
        const attrs = {
            key, style, align, list, layout: layout?.blocks[source] ?? null, ...directSpacing(paragraph),
            settings: directParagraphSettings(paragraph.settings), settingLocks: paragraph.settingLocks ?? 0,
        };
        if (source !== null) sourceByKey.set(key, source);
        if (readOnly) return schema.nodes.protected.create({ ...attrs, runs, reason: readOnlyReason });
        const content = runContent(runs, key, source !== null ? sourceRuns : null);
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
        const splitFrom = source === null ? sourceByKey.get(block.attrs.splitFromKey) : undefined;
        const saved = savedBySource.get(source ?? splitFrom);
        const spacing = directSpacing(block.attrs);
        if (block.type === schema.nodes.protected) {
            paragraphs.push(saved ?? {
                source, style, align, list, runs: block.attrs.runs, readOnly: true,
                readOnlyReason: block.attrs.reason, ...spacing,
            });
            return;
        }
        const runs = serializeRuns(block, saved, sourceRuns);
        // Omitting spacing preserves the saved value. Undo can restore style inheritance.
        if (saved && !sameSpacing(block.attrs, saved) && block.attrs.lineSpacing === null &&
            block.attrs.lineRule === null) spacing.lineRule = 'inherit';
        const settings = directParagraphSettings(block.attrs.settings);
        paragraphs.push({
            source, style, align, runs, readOnly: false, list, readOnlyReason: null, ...spacing,
            ...(settings || saved?.settings ? { settings: settings ?? {} } : {}),
            ...(splitFrom !== undefined ? { splitFrom } : {}),
        });
    });
    return paragraphs;
}

function recoveryParagraph(paragraph, index) {
    const heading = 'Paragraph ' + (index + 1);
    if (!paragraph) return heading + ' · No saved paragraph';
    const { style, align, list, runs, lineSpacing, lineRule, lineTwips } = paragraph;
    const details = [style.replace(/^heading(\d)$/, 'heading $1'), align + ' aligned'];
    if (list) details.push(list + ' list');
    if (lineSpacing != null) details.push('line spacing ' + lineSpacing);
    if (lineRule === 'inherit') details.push('inherited line spacing');
    if (lineTwips != null) details.push((lineRule === 'atLeast' ? 'minimum' : 'exact') + ' line spacing ' + lineTwips / 20 + ' pt');
    for (const [name, label] of Object.entries(paragraphMeasures)) {
        const value = paragraph.settings?.[name];
        if (value != null) details.push((label === 'before' || label === 'after' ? 'space ' + label : label + ' indent') + ' ' + value / 20 + ' pt');
    }
    if (paragraph.settings?.pageBreakBefore === true) details.push('page break before');
    if (paragraph.settings?.pageBreakBefore === false) details.push('page break before off');
    return [heading + ' · ' + details.join(', '), ...recoveryRuns(runs)].join('\n');
}

function recoveryRuns(runs) {
    const formattedRuns = [];
    for (const run of runs) {
        const format = markNames.filter(name => run[name]);
        for (const name of valueMarks) {
            if (run[name] != null) format.push(name + ' ' + run[name] + (name === 'size' ? ' pt' : ''));
        }
        if (format.length) formattedRuns.push('  ' + format.join(', ') + ': ' + JSON.stringify(run.text));
    }
    return [runs.map(run => run.text).join('') || '(empty)', ...formattedRuns];
}

function recoverObjectDraft(pending) {
    const { kind, initial, tableParagraph, target, fileSelected, action } = pending;
    if (kind === 'style') {
        return [styleValues(), initial].map(values => [objects.title.textContent,
            ...Object.entries(values).map(([field, value]) => field + ': ' + value)].join('\n'));
    }
    if (kind === 'reference') {
        const describe = value => {
            if (action === 'caption') return value.prefix + pending.reference.number + value.text;
            return (value.entries ?? [value]).map(entry =>
                `${entry.text} → ${pending.targets.get(entry.target)} · Page ${entry.page ?? contentsPage(entry.target)}`).join('\n') ||
                'No contents entries';
        };
        return [referenceValues(), pending.insert ? { entries: [] } : initial]
            .map(value => (referenceTitles[action] ?? objects.title.textContent) + '\n' + describe(value));
    }
    if (kind === 'pageSetup') {
        if (pending.story) {
            const { input, field } = pending.story;
            return [input.value, initial[field]].map(text => input.getAttribute('aria-label') + ': ' + text);
        }
        const describe = page => ['Page setup (pt)', ...pageFields.map(field =>
            field + ': ' + (Number.isFinite(page[field]) ? page[field] : '(empty)')),
            ...Object.keys(pageOptions).filter(field => field in page).map(field =>
                pageOptionLabels[field] + ': ' + page[field])].join('\n');
        return [describe(objectValues(kind)), describe(initial)];
    }
    const pictureProperties = ({ width, height, alt, name, alignment }) => [
        name != null ? 'Name: ' + (name || '(empty)') : '',
        alignment ? 'Alignment: ' + alignment : '',
        width && height ? `Size: ${width} × ${height} pt` : '',
        `Alternative text: ${alt || '(empty)'}`,
    ].filter(Boolean).join('\n');
    const reselect = 'Keep the original file you selected. Reselect it to restore this edit.';
    const grid = () => `Rows: ${authoring.rows.value || '(empty)'}\nColumns: ${authoring.columns.value || '(empty)'}`;
    const location = pending.offset === 0 ? `Before document block ${pending.anchorIndex + 1}`
        : pending.offset != null ? `In document block ${pending.anchorIndex + 1} at character ${pending.offset + 1}`
        : pending.anchorIndex >= 0 ? `After document block ${pending.anchorIndex + 1}` : 'At the end of the document';
    if (kind === 'text') {
        const heading = `Table paragraph ${tableParagraph + 1}\n`;
        if (pending.rich) {
            return [objectValues(kind).runs, pending.paragraph.runs].map(runs => heading + recoveryRuns(runs).join('\n'));
        }
        return [heading + cellEdit.input.value, heading + initial.text];
    }
    if (kind === 'picture') {
        const location = `Document block ${pending.anchorIndex + 1}` +
            (tableParagraph == null ? '' : `, table paragraph ${tableParagraph + 1}`);
        const heading = fileSelected ? 'Replace picture' : 'Edit picture properties';
        const description = `${heading}\n${location}\n${pictureProperties(objectValues(kind))}`;
        return [fileSelected ? `${description}\n${reselect}` : description,
            `Original picture\n${location}\n${pictureProperties(initial)}`];
    }
    if (kind === 'upload') {
        const { width, height } = pending.image ?? {};
        const local = [`Insert picture\n${location}`, pictureProperties({ width, height, alt: authoring.alt.value })];
        local.push(fileSelected ? reselect : 'Select the original file to insert this picture.');
        return [local.join('\n'), 'No picture inserted at this location.'];
    }
    if (kind === 'insertTable') {
        return [`Insert table\n${location}\n${grid()}`, 'No table inserted at this location.'];
    }
    const { table, row, column, cell } = target;
    const context = `Document block ${pending.anchorIndex + 1}, ${authoring.context.textContent.toLowerCase()}`;
    const local = [tableActionLabel(action), context];
    if (!authoring.grid.hidden) local.push(grid());
    if (!authoring.sizeField.hidden) local.push(`${authoring.sizeLabel.textContent}: ${authoring.size.value || '(empty)'}`);
    if (!authoring.colorField.hidden) local.push(`${authoring.colorLabel.textContent}: ${authoring.color.value}`);
    const original = ['Original table layout', context, `Rows: ${table.rows.length}\nColumns: ${table.columns.length}`];
    if (tableProperties.has(action)) {
        for (const [input, initial] of pending.initialFields) {
            const label = input.id.replace('word-table-', '').replaceAll('-', ' ');
            local.push(`${label}: ${tableFieldValue(input) || '(default)'}`);
            original.push(`${label}: ${initial || '(default)'}`);
        }
    }
    if (cell.rowSpan > 1 || cell.colSpan > 1) original.push(`Cell spans ${cell.rowSpan} rows and ${cell.colSpan} columns.`);
    const savedSize = action === 'rowHeight' ? table.rows[row].heightTwips
        : action === 'columnWidth' ? table.columns[column] : null;
    if (savedSize != null) original.push(`${authoring.sizeLabel.textContent}: ${savedSize / 20}`);
    return [local.join('\n'), original.join('\n')];
}

function recoveryReport() {
    const local = [];
    const comparison = [];
    const latest = Boolean(recoveryParagraphs && !objectDraft && !draft && !commentDraft);
    if (view && baseline) {
        const doc = inlineDraft() ? draft.originalState.doc : view.state.doc;
        const before = new Map(baseline.children.map((block, index) => [block.attrs.key, { block, index }]));
        const attempted = uncertainDocument && new Map(uncertainDocument.children.map(block => [block.attrs.key, block]));
        const paragraphs = serialize(doc);
        const saved = latest ? recoveryParagraphs : savedRevision.paragraphs;
        doc.forEach((block, _, index) => {
            const original = before.get(block.attrs.key);
            before.delete(block.attrs.key);
            const sent = attempted?.get(block.attrs.key);
            attempted?.delete(block.attrs.key);
            if (original && block.eq(original.block) && (!attempted || sent && block.eq(sent))) return;
            local.push(recoveryParagraph(paragraphs[index], index));
            comparison.push(original ? recoveryParagraph(saved[original.index], original.index) : 'Inserted paragraph · No original paragraph');
        });
        for (const { index } of before.values()) {
            local.push('Removed paragraph ' + (index + 1));
            comparison.push(recoveryParagraph(saved[index], index));
        }
        uncertainDocument?.forEach((block, _, index) => {
            if (attempted.has(block.attrs.key) && !before.has(block.attrs.key)) {
                local.push('Removed locally added paragraph ' + (index + 1));
                comparison.push('No original paragraph for this insertion.');
            }
        });
        if (inlineDraft()) {
            const proposed = serialize(view.state.doc);
            local.push('Suggested text\n' + suggestedBlocks(view.state.doc)
                .map((_, index) => recoveryParagraph(proposed[draft.index + index], draft.index + index)).join('\n\n'));
            comparison.push('Text before the suggestion\n' + draft.originals.map(blockText).join('\n'));
        }
        if (panelDraft() && review.input.value) {
            local.push('Review draft\n' + review.input.value);
            comparison.push('No saved review draft.');
        }
    }
    if (objectDraft && (objectDraft.kind === 'insertTable' || objectDraft.insert || objectChanged())) {
        const [edits, original] = recoverObjectDraft(objectDraft);
        local.push(edits);
        comparison.push(original);
    }
    return { local: local.join('\n\n'), comparison: comparison.join('\n\n'), latest };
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

const refreshedReferences = new WeakSet();

function documentGuard() {
    return new Plugin({
        filterTransaction(tr, state) {
            if (!tr.docChanged || refreshedReferences.has(tr)) return true;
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
            // A join may empty a destination, but must never orphan a native link.
            state.doc.forEach(node => {
                if (node.isTextblock && node.attrs.layout?.bookmark != null && !keys.has(node.attrs.key)) valid = false;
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
    const style = headingLevel(block) && (atEnd || atStart) ? 'normal' : block.attrs.style;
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

function insertPageBreak(state, dispatch) {
    if (!canEdit || writeBlocked() || view.composing || protectedFormattingTarget(state)) return false;
    const target = state.selection.$from.parent;
    if (!target.isTextblock || target.attrs.settingLocks & settingLocks.pageBreakBefore) return false;
    if (!dispatch) return true;

    const tr = state.tr.deleteSelection();
    const { $from } = tr.selection;
    const block = $from.parent;
    const { attrs } = block;
    if (!block.isTextblock || attrs.settingLocks & settingLocks.pageBreakBefore) return false;
    const layout = attrs.layout?.bookmark == null ? attrs.layout : { paragraph: attrs.layout.paragraph };
    const newBlock = { ...attrs, layout, key: ++nextKey, splitFromKey: sourceByKey.has(attrs.key) ? attrs.key : attrs.splitFromKey };
    const withBreak = attrs => ({ ...attrs, settings: { ...attrs.settings, pageBreakBefore: true } });
    if ($from.parentOffset === 0 && block.content.size) {
        tr.insert($from.before(), schema.nodes.paragraph.create(newBlock));
        tr.setNodeMarkup($from.before() + 2, null, withBreak(attrs));
    } else {
        tr.split($from.pos, 1, [{ type: schema.nodes.paragraph, attrs: withBreak(newBlock) }]);
    }
    tr.setSelection(TextSelection.create(tr.doc, $from.pos + 2));
    const marks = withoutOrigin(state.storedMarks ?? state.selection.$from.marks());
    if (marks.length) tr.ensureMarks(marks);
    dispatch(closeHistory(tr).scrollIntoView());
    dispatch(closeHistory(view.state.tr));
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
                const settings = left.content.size || right.attrs.settings?.pageBreakBefore !== true
                    ? attrs.settings : directParagraphSettings({
                        ...attrs.settings, pageBreakBefore: left.attrs.settings?.pageBreakBefore,
                    });
                tr.setNodeMarkup(pos - left.nodeSize, null, { ...attrs, settings });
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
const pasteFontPattern = /^[\p{L}\p{N}][\p{L}\p{N}\p{M} ._'-]{0,254}$/u;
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

function applyTextFormatting(tr, changes, from = tr.selection.from, to = tr.selection.to) {
    const $cursor = from === to ? tr.selection.$cursor : null;
    for (const [name, value] of Object.entries(changes)) {
        const type = schema.marks[name];
        if (name === 'highlight') {
            const mark = type.create({ value: value ?? 'none' });
            const colored = marks => Boolean(highlightColors[type.isInSet(marks)?.attrs.value]);
            if ($cursor) {
                if (value !== null || colored(tr.storedMarks ?? $cursor.marks())) tr.addStoredMark(mark);
            } else if (value !== null) {
                tr.addMark(from, to, mark);
            } else {
                tr.doc.nodesBetween(from, to, (run, pos) => {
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
}

function formatCommand(changes) {
    return (state, dispatch) => {
        if (!canEdit || protectedFormattingTarget(state)) return true;
        const tr = state.tr;
        applyTextFormatting(tr, changes);
        if (dispatch && (tr.docChanged || tr.storedMarksSet)) {
            dispatch(Object.hasOwn(changes, 'highlight') || Object.hasOwn(changes, 'verticalAlign') ? closeHistory(tr) : tr);
        }
        return true;
    };
}

const clearTextFormatting = Object.fromEntries(formatting.map(name => [name, null]));
const clearDirectFormatting = formatCommand(clearTextFormatting);

let formatPainter;

function setFormatPainter(source) {
    formatPainter = source;
    controls.painter.setAttribute('aria-pressed', String(Boolean(source)));
    controls.painterHint.textContent = source ? 'Drag to paint or select and press Enter. Esc cancels.' : '';
}

function toggleFormatPainter() {
    const { state } = view;
    if (formatPainter) {
        setFormatPainter(null);
    } else {
        if (controls.painter.disabled || view.composing || writeBlocked() || protectedFormattingTarget(state)) return;
        const { $cursor, from, to } = state.selection;
        // A mixed selection samples the first character in document order, even when selected backwards.
        let marks = $cursor ? state.storedMarks ?? $cursor.marks() : null;
        if (!$cursor) state.doc.nodesBetween(from, to, node => {
            if (node.isText) marks ??= node.marks;
            return !marks;
        });
        if (!marks) return;
        const values = runFormat(marks);
        const changes = Object.fromEntries(formatting.map(name => [name, values[name] || null]));
        setFormatPainter({ doc: state.doc, selection: state.selection, changes });
    }
    view.focus();
}

function paintSelection() {
    const { state } = view;
    if (!formatPainter || state.selection.empty || state.selection.eq(formatPainter.selection)) return;
    const { doc, changes } = formatPainter;
    setFormatPainter(null);
    if (!canEdit || writeBlocked() || draft || commentDraft || objectDraft || view.composing ||
        state.doc !== doc || protectedFormattingTarget(state)) return;
    const tr = state.tr;
    applyTextFormatting(tr, changes);
    if (!tr.doc.eq(state.doc)) view.dispatch(closeHistory(tr));
}

function clearFormatting(state, dispatch) {
    if (!canEdit || protectedFormattingTarget(state)) return;
    const blocks = editableSelection(state);
    if (!blocks.length) return;

    const { $cursor, from, to } = state.selection;
    const tr = state.tr;
    applyTextFormatting(tr, clearTextFormatting, $cursor?.start() ?? from, $cursor?.end() ?? to);
    // A partial text selection leaves the enclosing paragraph's style intact.
    for (const { block, pos } of blocks) {
        if (block.attrs.style !== 'normal' && ($cursor || (from <= pos + 1 && to >= pos + block.nodeSize - 1))) {
            let { layout } = block.attrs;
            // Its imported typography belongs to the old style. Keep the paragraph geometry.
            if (layout?.paragraph) {
                const paragraph = { ...layout.paragraph, font: null, size: null, color: null, bold: false, italic: false };
                layout = { ...layout, paragraph };
            }
            tr.setNodeMarkup(pos, null, { ...block.attrs, style: 'normal', layout });
        }
    }
    if (!tr.docChanged && $cursor && state.storedMarks) applyTextFormatting(tr, clearTextFormatting);
    if (tr.docChanged || tr.storedMarksSet) dispatch(closeHistory(tr));
}

function markCommand(name) {
    const command = toggleMark(schema.marks[name], null, { removeWhenPresent: false });
    return (state, dispatch) => {
        if (!canEdit || touchesProtected(state.doc, state.selection.from, state.selection.to)) return true;
        return command(state, dispatch);
    };
}

function toggleScript(value) {
    const { state } = view;
    if (writeBlocked() || view.composing) return;
    const current = activeValue(state, schema.marks.verticalAlign);
    formatCommand({ verticalAlign: current === value ? null : value })(state, view.dispatch);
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
    if (spacing) {
        editParagraphLayout(attrs => attrs.settingLocks & settingLocks.line ? attrs
            : { ...attrs, lineSpacing: value, lineRule: null, lineTwips: null });
        return;
    }
    const { state } = view;
    const tr = state.tr;
    for (const { block, pos } of editableSelection(state)) {
        if (block.attrs[attribute] !== value) {
            const previous = block.attrs.layout;
            const layout = attribute !== 'style' ? previous : previous?.bookmark == null ? null
                : { bookmark: previous.bookmark, reference: previous.reference };
            tr.setNodeMarkup(pos, null, { ...block.attrs, [attribute]: value, layout });
        }
    }
    if (tr.docChanged) {
        if (state.storedMarks) tr.ensureMarks(state.storedMarks);
        view.dispatch(tr);
    }
}

function editParagraphLayout(update) {
    const { state } = view;
    if (!canEdit || writeBlocked() || view.composing || protectedFormattingTarget(state)) return;
    const tr = state.tr;
    for (const { block, pos } of editableSelection(state)) {
        const attrs = update(block.attrs);
        if (!sameParagraphSettings(attrs.settings, block.attrs.settings) || !sameSpacing(attrs, block.attrs)) {
            tr.setNodeMarkup(pos, null, attrs);
        }
    }
    if (!tr.docChanged) return;
    if (state.storedMarks) tr.ensureMarks(state.storedMarks);
    view.dispatch(closeHistory(tr));
    view.dispatch(closeHistory(view.state.tr));
}

function adjustParagraphIndent(direction) {
    editParagraphLayout(attrs => {
        if (attrs.settingLocks & settingLocks.leftTwips) return attrs;
        const current = paragraphGeometry(attrs)?.left ?? 0;
        if (direction < 0 && current <= 0 || direction > 0 && current === maxTwips / 20) return attrs;
        const next = direction < 0 ? Math.max(0, Math.round(current * 20) - 360)
            : Math.min(maxTwips, Math.round(current * 20) + 360);
        return { ...attrs, settings: { ...attrs.settings, leftTwips: next } };
    });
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
    const resetText = source === 'inherited' ? `${inherited}${unit}` : unit ? 'Use style size' : 'Use style font';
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
            select.lastElementChild.append(option);
            option.selected = true;
        }
    }
    const description = mixed ? 'Mixed values' : source === 'inherited'
        ? `${inherited}${unit} inherited from the paragraph style`
        : `${value}${unit} applied directly. Choose "${resetText}" to reset.`;
    select.title = `${label}: ${description}`;
    select.setAttribute('aria-description', description);
}

function inheritedTypography(blocks, property) {
    function value({ style, list, layout } = {}) {
        const imported = layout?.paragraph?.[property];
        if (imported != null) return imported;
        // Lists render as paragraphs regardless of the underlying paragraph style.
        const heading = !list && headingSizes[style];
        if (property === 'size') return heading || 12;
        if (property === 'color') return heading ? '#204d80' : !list && style === 'quote' ? '#495c75' : '#14171c';
        return 'Aptos';
    }
    const first = value(blocks[0]?.block.attrs);
    return blocks.every(({ block }) => value(block.attrs) === first) ? first : mixedValue;
}

function updateHighlight(state) {
    const value = state ? activeValue(state, schema.marks.highlight, 'none') : 'none';
    const chosen = highlightPicker.setSelected(option => option.dataset.highlight === value);
    const name = value === mixedValue ? 'Mixed colors' : chosen?.getAttribute('aria-label') ??
        (value === 'none' ? 'No color' : value.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase());
    controls.highlight.setAttribute('aria-description', name);
    controls.highlight.title = `Text highlight color: ${name}`;
    controls.highlight.dataset.value = value === mixedValue ? 'mixed' : value;
    controls.highlight.style.setProperty('--highlight-color', highlightColors[value] ?? '');
}

function inheritedSpacing({ style, list, layout }) {
    const paragraph = paragraphGeometry({ layout });
    if (validSpacing(paragraph?.exactLineHeight)) return `Exactly ${paragraph.exactLineHeight} pt from style`;
    if (validSpacing(paragraph?.minimumLineHeight)) return `At least ${paragraph.minimumLineHeight} pt from style`;
    if (validSpacing(paragraph?.lineHeight)) return `${Number(paragraph.lineHeight.toFixed(3))} from style`;
    // The fallback is a browser line height, not an explicit setting in the file.
    return !list && style?.startsWith('heading') ? '1.2 in browser' : '1.35 in browser';
}

function updateSpacing(blocks) {
    const first = blocks[0]?.block.attrs ?? {};
    const locked = blocks.some(({ block }) => block.attrs.settingLocks & settingLocks.line);
    const inherited = !first.lineRule && first.lineSpacing == null;
    let label = inherited ? inheritedSpacing(first) : '';
    const mixed = blocks.some(({ block }) => !sameSpacing(block.attrs, first) ||
        inherited && inheritedSpacing(block.attrs) !== label);
    for (const option of byId('spacing-options').children) option.setAttribute('aria-disabled', String(locked));
    const selected = spacingPicker.setSelected(option => !locked && !mixed && (inherited
        ? option.dataset.spacing === 'inherit' : Number(option.dataset.spacing) === first.lineSpacing));
    let description = label;
    if (locked) {
        label = 'Imported';
        description = 'Imported line spacing';
    } else if (mixed) {
        label = 'Mixed';
        description = 'Mixed line spacing';
    } else if (first.lineRule) {
        const rule = first.lineRule === 'exact' ? 'exactly' : 'at least';
        const value = `${first.lineTwips / 20} pt`;
        label = `${first.lineRule === 'exact' ? 'Exactly' : 'At least'} ${value}`;
        description = `Imported line spacing, ${rule} ${value}`;
    } else if (first.lineSpacing != null) {
        label = String(first.lineSpacing);
        description = selected ? `${label} lines` : `Imported line spacing, ${label} lines`;
    }
    if (spacingValue.textContent !== label) spacingValue.textContent = label;
    controls.spacing.toggleAttribute('data-inherited', !locked && !mixed && inherited);
    controls.spacing.setAttribute('aria-description', description);
    controls.spacing.title = selected ? `Line spacing: ${description}` : description;
}

function updateMarkButtons(state, enabled) {
    for (const button of controls.marks) {
        button.disabled = !enabled;
        button.setAttribute('aria-pressed', enabled ? activeMark(state, schema.marks[button.dataset.mark]) : 'false');
    }
}

function updateToolbar() {
    const { state } = view;
    const focusedHeading = protectedHeadings.get(protectedPreview(document.activeElement));
    const blocks = focusedHeading ? [{ block: focusedHeading }] : editableSelection(state);
    const enabled = canEdit && !focusedHeading && blocks.length > 0;
    const marksEnabled = enabled && !protectedFormattingTarget(state);
    const layoutEnabled = marksEnabled && !writeBlocked();
    controls.painter.disabled = !layoutEnabled || Boolean(draft || commentDraft || objectDraft);
    if (formatPainter && (controls.painter.disabled || formatPainter.doc !== state.doc)) setFormatPainter(null);
    updateHistoryButtons();
    updateStyle(blocks, enabled, layoutEnabled);
    if (objectDraft?.rich) updateMarkButtons(objectDraft.rich.state, cellWritable(objectDraft));
    else updateMarkButtons(state, marksEnabled);
    for (const button of controls.scripts) {
        button.disabled = !layoutEnabled;
        const mark = schema.marks.verticalAlign.create({ value: button.id });
        button.setAttribute('aria-pressed', marksEnabled ? activeMark(state, mark) : 'false');
    }
    controls.link.disabled = !layoutEnabled;
    if (linkDialog.open && (!layoutEnabled || !currentLinkTarget(state))) closeLink(false);
    for (const button of controls.alignments) {
        button.disabled = !enabled;
        button.setAttribute('aria-pressed', String(enabled && blocks.every(({ block }) => block.attrs.align === button.dataset.align)));
    }
    for (const control of [controls.font, controls.size, controls.color, controls.clear, controls.highlight]) {
        control.disabled = !marksEnabled;
    }
    controls.spacing.disabled = !layoutEnabled;
    const hasLockedIndent = blocks.some(({ block }) => block.attrs.settingLocks & settingLocks.leftTwips);
    controls.increaseIndent.disabled = controls.decreaseIndent.disabled = !layoutEnabled || hasLockedIndent;
    controls.pageBreak.disabled = !layoutEnabled || !state.selection.$from.parent.isTextblock ||
        Boolean(state.selection.$from.parent.attrs.settingLocks & settingLocks.pageBreakBefore);
    const direct = mark => focusedHeading ? null : activeValue(state, mark);
    updateSelect(controls.font, direct(schema.marks.font), inheritedTypography(blocks, 'font'));
    updateSelect(controls.size, direct(schema.marks.size), inheritedTypography(blocks, 'size'), ' pt');
    const color = direct(schema.marks.color) ?? inheritedTypography(blocks, 'color');
    controls.color.value = color === mixedValue ? '#000000' : color;
    controls.color.parentElement.toggleAttribute('data-mixed', color === mixedValue);
    controls.color.parentElement.title = color === mixedValue ? 'Mixed text colors' : `Text color: ${color}`;
    controls.color.parentElement.style.setProperty('--text-color', controls.color.value);
    updateHighlight(focusedHeading ? null : state);
    updateSpacing(blocks);
    for (const [list, button] of [['bullet', controls.bullet], ['ordered', controls.ordered]]) {
        button.disabled = !marksEnabled;
        button.setAttribute('aria-pressed', String(marksEnabled && blocks.every(({ block }) => block.attrs.list === list)));
    }
    controls.findToggle.disabled = false;
    updateAuthoringToolbar();
    const { $head } = state.selection;
    const index = $head.index(0) - ($head.depth === 0 ? 1 : 0);
    const current = focusedHeading ? headings.find(heading => heading.key === focusedHeading.attrs.key)
        : headings.findLast(heading => heading.index <= index);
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
                    let cancelResize;
                    const render = hits => {
                        cancelResize?.();
                        const dom = DOMSerializer.renderSpec(document, protectedDOM(node, hits)).dom;
                        if (node.attrs.layout?.picture || node.attrs.layout?.table) cancelResize = bindPictureResize(node, dom);
                        return dom;
                    };
                    let hits = hitsOf(decorations);
                    const dom = render(hits);
                    if (node.attrs.layout?.table) bindTableResize(node, dom);
                    if (isHeading(node.attrs.style)) protectedHeadings.set(dom, node);
                    const activate = event => {
                        if (cellEdit.form.contains(event.target) || objectDraft) return;
                        if (event.type === 'click' && event.detail && tableSeparator(event)) return;
                        const cell = authoringCell(event.target);
                        if (cell) selectTableCell(node, cell);
                        const object = event.target.closest('[data-object-edit]');
                        if (object) {
                            const selection = document.getSelection();
                            if (event.type === 'click' && selection && !selection.isCollapsed &&
                                selection.containsNode(object, true)) return;
                            const coords = event.type === 'click' && event.detail ? { left: event.clientX, top: event.clientY } : null;
                            openObjectEdit(node, object, { coords });
                            return;
                        }
                        const link = event.target.closest('[data-word-link]');
                        if (link) {
                            event.preventDefault();
                            const destination = Number(link.dataset.wordLink);
                            if (!Number.isSafeInteger(destination) || destination < 0) return;
                            const target = editor.dom.querySelector('#word-bookmark-' + destination);
                            if (!target) return;
                            if (target.getAttribute('contenteditable') === 'false') {
                                target.focus({ preventScroll: true });
                            } else {
                                const pos = editor.posAtDOM(target, 0);
                                editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, pos)));
                                editor.focus();
                            }
                            target.scrollIntoView({ block: 'start' });
                            return;
                        }
                        if (dom.dataset.wordReference) {
                            if (event.type !== 'click' || event.target.closest('.word-edit-reference') ||
                                document.getSelection()?.isCollapsed) openReference(dom, node, dom.dataset.wordReference, event);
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
                    if (dom.dataset.wordReference === 'caption') dom.addEventListener('dblclick', activate);
                    dom.addEventListener('contextmenu', event => openObjectMenu(node, event));
                    dom.addEventListener('focusin', event => {
                        if (objectDraft?.kind === 'text') return;
                        const cell = authoringCell(event.target);
                        if (cell) selectTableCell(node, cell);
                    });
                    dom.addEventListener('keydown', event => {
                        if (cellEdit.form.contains(event.target) || captionEdit.editor.contains(event.target) ||
                            event.isComposing || event.defaultPrevented) return;
                        if (node.attrs.layout?.table && handleProtectedTableKey(node, dom, event)) {
                            event.preventDefault();
                            return;
                        }
                        if (!event.altKey && !event.ctrlKey && !event.metaKey &&
                            (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10')) {
                            if (!event.repeat) openObjectMenu(node, event);
                            return;
                        }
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
                        destroy() { cancelResize?.(); },
                        // Keep ProseMirror from moving a click on the protected
                        // preview to a nearby editable caret in Suggesting.
                        stopEvent: event => event.type === 'keydown' || dom.dataset.wordReference === 'caption' ||
                            Boolean(event.target.closest?.('[data-word-link], .word-edit-reference, [data-object-edit], .word-picture-handle, [data-word-cell], #word-cell-edit')) ||
                            (mode === 'suggesting' && event.type === 'mousedown'),
                        update(newNode, newDecorations) {
                            if (!newNode.eq(node)) return false;
                            if (objectDraft?.action === 'caption' && objectDraft.trigger === dom) return true;
                            if (objectDraft?.kind === 'text' && dom.contains(objectDraft.trigger)) return true;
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

function headingLevel(block) {
    const level = block.attrs.layout?.paragraph?.outlineLevel;
    if (Number.isInteger(level) && level >= 1 && level <= 9) return level;
    return isHeading(block.attrs.style) ? Number(block.attrs.style.at(-1)) : 0;
}

function headingText(block) {
    return headingLevel(block) ? blockText(block).trim() : '';
}

function outlineHeading(block, index, text, previous) {
    const { key } = block.attrs;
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
            if (phoneHeader.matches) controls.outline.open = false;
            if (block.isTextblock) {
                view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, pos + 1)));
                if (!view.editable) view.dom.focus({ preventScroll: true });
                view.focus();
            } else {
                if (!target.hasAttribute('tabindex')) target.tabIndex = -1;
                target.focus({ preventScroll: true });
            }
            target.scrollIntoView({ block: 'start' });
        });
        item.append(button);
    }
    heading.index = index;
    heading.item.dataset.level = headingLevel(block);
    if (heading.button.textContent !== text) heading.button.textContent = text;
    return heading;
}

function collectDocumentDetails(doc) {
    let wordCount = 0;
    let hasParagraph = false;
    const previous = new Map(headings.map(heading => [heading.key, heading]));
    const next = [];
    doc.forEach((block, _, index) => {
        wordCount += words(block);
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
    return { doc, wordCount, hasParagraph };
}

function updateDocumentDetails(previousDoc, edit) {
    const { doc } = view.state;
    if (edit && documentDetails?.doc === previousDoc) {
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
    if (documentDetails?.doc !== doc) {
        documentDetails = collectDocumentDetails(doc);
    }
    const { wordCount, hasParagraph } = documentDetails;
    controls.outlineEmpty.hidden = headings.length > 0;
    const count = `${wordCount.toLocaleString()} ${wordCount === 1 ? 'word' : 'words'}`;
    if (controls.wordCount.value !== count) controls.wordCount.value = count;
    byId('suggest-help').hidden = !hasParagraph;
    updateCommentButton();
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
    document.body.toggleAttribute('data-word-recovery', Boolean(changed || draft || commentDraft || objectDraft || uncertainDocument));
    controls.save.disabled = !canEdit || !changed || saving || writeBlocked() || Boolean(session.saveBlock);
    if (view) updateAuthoringToolbar();
    updateSaveLabel(changed);
}

function updateSaveLabel(changed = dirty()) {
    if (saving || reviewing || objectDraft?.saving) setStatus('saving', 'Saving…');
    else if (writeBlocked()) setStatus('error', 'Reload required');
    else if (session.saveBlock && (allowEditing || canReview || changed)) setStatus('error', 'Save blocked');
    else if (saveFailure) setStatus('error', 'Save failed');
    else if (draft || commentDraft && panelDraftChanged() || objectDraft && objectDraftHasEdits()) setStatus('dirty', 'Draft');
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

function useRevision(data, reviewResult) {
    if (byId(objectMenuId)) window.CellBridgeMenu.close();
    savedRevision = data;
    const hasContents = data.layout?.blocks?.some(block => block?.reference?.kind === 'entry');
    const contentsAction = hasContents ? 'Update table of contents' : 'Insert table of contents';
    references.button.setAttribute('aria-label', contentsAction);
    references.button.title = contentsAction + ' from headings (TOC)';
    renderStyleGallery(data.layout?.styles ?? []);
    setPageSize(data.layout?.page);
    const page = data.layout?.page;
    const availableOptions = ['Page size', 'orientation', 'margins'];
    const editablePage = pageSetupAvailable();
    for (const kind of ['header', 'footer']) {
        const first = editablePage && pageStoryTarget(page, kind, true);
        const standard = editablePage && pageStoryTarget(page, kind, false);
        controls.editor.toggleAttribute('data-edit-first-' + kind, Boolean(first));
        controls.editor.toggleAttribute('data-edit-' + kind, Boolean(standard));
        if (first || standard || editablePage && page[kind + 'Distance'] != null) availableOptions.push(kind);
    }
    if (page?.footerPageNumbering != null) availableOptions.push('page numbers');
    pageSetup.button.title = availableOptions.join(', ');
    allowEditing = data.canEdit && !data.trackChanges;
    canReview = data.canReview ?? data.canEdit;
    // Commented paragraphs are protected. Keep Editing available when a comment
    // protects the last editable paragraph, with document changes still gated by canEdit.
    editingModeAvailable = allowEditing || (editingModeAvailable && canReview && !data.trackChanges &&
        data.comments?.length > 0 && data.paragraphs.every(paragraph => paragraph.readOnly));
    if (!mode || (mode === 'editing' && !editingModeAvailable) || (mode === 'suggesting' && !canReview)) {
        mode = editingModeAvailable ? 'editing' : canReview ? 'suggesting' : 'viewing';
    }
    review.mode.options[0].disabled = !editingModeAvailable;
    review.mode.options[1].disabled = !canReview;
    review.mode.title = data.trackChanges ? 'Track Changes is on. Submit edits as suggestions.' : 'Document mode';
    review.mode.parentElement.hidden = false;
    review.toggle.hidden = false;
    reviewsBySource = new Map();
    for (const item of [...(data.revisions ?? []), ...(data.comments ?? [])]) {
        if (!reviewsBySource.has(item.source)) reviewsBySource.set(item.source, []);
        reviewsBySource.get(item.source).push(item);
    }
    renderReviews(reviewResult);
    controls.name.textContent = data.name;
    controls.name.title = data.name;
    document.title = `${data.name} · CellBridge`;
}

// A normal heading save can also change the cached text of a linked contents
// row. Patch only these server-owned leaves, keeping the caret, unsaved typing
// and local undo history. Use the same values in the saved comparison document.
function refreshContentsRows(snapshot, data) {
    const changed = new Map();
    snapshot.forEach((block, _, index) => {
        if (block.attrs.layout?.reference?.kind !== 'entry') return;
        const { runs, source, readOnly } = data.paragraphs[index];
        const reference = data.layout?.blocks[source]?.reference;
        if (!readOnly || reference?.kind !== 'entry' || blockText(block) === runs.map(run => run.text).join('')) return;
        const layout = { ...block.attrs.layout, reference };
        changed.set(block.attrs.key, { ...block.attrs, layout, runs });
    });
    if (!changed.size) return snapshot;
    const tr = view.state.tr.setMeta('addToHistory', false);
    view.state.doc.forEach((block, pos) => {
        const attrs = changed.get(block.attrs.key);
        if (attrs) tr.setNodeMarkup(pos, null, attrs);
    });
    refreshedReferences.add(tr);
    const same = view.state.doc === snapshot;
    view.updateState(view.state.apply(tr));
    if (same) return view.state.doc;
    return schema.nodes.doc.create(null, snapshot.children.map(block => {
        const attrs = changed.get(block.attrs.key);
        return attrs ? block.type.create(attrs) : block;
    }));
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
    const body = JSON.stringify({ version: revision.version, history: revision.history ?? undefined, ...change });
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
        const changedLocally = !block.eq(originalBlock) || !sameSpacing(directSpacing(edited), before) ||
            !sameParagraphSettings(edited.settings, before.settings);
        const changedRemotely = !sameSpacing(before, latest) || !sameParagraphSettings(before.settings, latest.settings) ||
            (before.settingLocks ?? 0) !== (latest.settingLocks ?? 0) || !sameRuns(before.runs, latest.runs);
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
    if (!sameMergeAuthority(base, fresh) || fresh.version === base.version || fresh.version === '') return null;
    const merged = canReconcileSave(snapshot) && mergeParagraphs(snapshot, paragraphs, base, fresh);
    if (!merged) {
        // Compare by paragraph position only when both reads have the same slots.
        if (fresh.paragraphs.length === base.paragraphs.length &&
            fresh.paragraphs.every((paragraph, index) => paragraph.source === base.paragraphs[index].source)) {
            recoveryParagraphs = fresh.paragraphs;
        }
        return null;
    }

    // Freeze input while the retry is in flight so its response can replace
    // the editor state without discarding a newer edit or composition.
    reconciling = true;
    updateReviewControls();
    const saved = await post(attempt, { paragraphs: merged }, fresh);
    if (!canReconcileSave(snapshot) || !sameMergeAuthority(fresh, saved) ||
        saved.paragraphs.length !== merged.length ||
        merged.some((paragraph, index) => !sameParagraphShape(paragraph, saved.paragraphs[index]) ||
            !sameSpacing(directSpacing(paragraph), saved.paragraphs[index]) ||
            !sameParagraphSettings(paragraph.settings, saved.paragraphs[index].settings) ||
            paragraphText(paragraph) !== paragraphText(saved.paragraphs[index]))) return null;
    return saved;
}

function clearServerHistory() {
    serverUndo.length = serverRedo.length = 0;
}

// Each server operation separates two independent ProseMirror histories.
// Only its proof can restore the package. Keep local steps with the exact
// revision they belong to, never apply them across a change in document shape.
function recordServerChange(data, source) {
    const target = source?.pop();
    if (!source) serverRedo.length = 0;
    if (data.historyReset || !data.history) clearServerHistory();
    if (data.history) {
        const destination = source === serverUndo ? serverRedo : serverUndo;
        const state = view.state;
        // A new server edit branches just like typing after a local Undo.
        const skip = source ? excludedRedo : redoDepth(state);
        const local = !data.historyReset && (undoDepth(state) || redoDepth(state) > skip)
            ? { state: state.reconfigure({ plugins: [editorHistory] }), skip,
                paragraphs: savedRevision.paragraphs, mergeScope: savedRevision.mergeScope }
            : null;
        destination.push({ restore: data.history, local });
        if (destination.length > 100) destination.shift();
    }
    return data.historyReset ? null : target?.local;
}

function localHistoryDepth(undoing) {
    return undoing ? undoDepth(view.state) : redoDepth(view.state) - (inlineDraft() ? 0 : excludedRedo);
}

function canUseHistory(undoing) {
    if (mode === 'viewing' || reviewing || reconciling || writeBlocked() || savedRevision.canWrite === false) return false;
    if (objectDraft?.rich) return cellWritable(objectDraft) &&
        (undoing ? undoDepth : redoDepth)(objectDraft.rich.state) > 0;
    if (inlineDraft()) return canSuggest() && localHistoryDepth(undoing) > 0;
    if (localHistoryDepth(undoing)) return canEdit;
    return Boolean(canReview && !peerRefreshPending && !draft && !commentDraft && !objectDraft &&
        !paragraphDialog.open && !linkDialog.open && savedRevision.history && (undoing ? serverUndo : serverRedo).length);
}

function updateHistoryButtons() {
    controls.undo.disabled = !canUseHistory(true);
    controls.redo.disabled = !canUseHistory(false);
}

function applyHistory(undoing) {
    if (!canUseHistory(undoing)) return;
    const editor = objectDraft?.rich ?? view;
    if (editor.composing) return;
    if (objectDraft?.rich || localHistoryDepth(undoing)) (undoing ? undo : redo)(editor.state, editor.dispatch);
    else void restoreHistory(undoing ? serverUndo : serverRedo);
}

async function restoreHistory(source) {
    const target = source.at(-1);
    const focused = document.activeElement;
    const returnToEditor = view.dom.contains(focused) || focused === controls.undo || focused === controls.redo;
    reviewing = true;
    updateReviewControls();
    try {
        // An undo of saved typing is itself a pending paragraph save. Finish
        // it first so the reverse proof includes precisely those changes.
        if (!await session.flush() || dirty() || writeBlocked() || peerRefreshPending ||
            source.at(-1) !== target || !canReview || !savedRevision.history) return;
        const data = await post(session, { restore: target.restore });
        const local = recordServerChange(data, source);
        clearTableCell();
        installServerRevision(data, local);
        review.status.textContent = source === serverUndo ? 'Change undone.' : 'Change redone.';
    } catch (error) {
        if (error.status === 409) {
            saveFailure = { conflict: true };
            clearServerHistory();
        } else if (error.status === 410 || error.status === 422) source.length = 0;
        showNotice(session.recoveryMessage ? '' : error.message);
    } finally {
        reviewing = false;
        updateReviewControls();
        // A disabled history button or a removed table cell can lose focus
        // while the save is pending. Respect a move to another control.
        if (returnToEditor && document.activeElement === document.body && editorIsEditable()) view.focus();
    }
}

function replaceSavedDocument(paragraphs, select, local) {
    const query = searchKey.getState(view.state).query;
    const commentTarget = commentAnchor();
    const previous = view.state.doc;
    const mapping = local && local.mergeScope === savedRevision.mergeScope &&
        JSON.stringify(local.paragraphs) === JSON.stringify(paragraphs) && mapSavedSources(local.state.doc, paragraphs);
    const { plugins } = view.state;
    if (mapping) {
        sourceByKey = mapping.blocks;
        sourceRuns = mapping.runs;
        baseline = local.state.doc;
        excludedRedo = local.skip;
        const state = local.state.reconfigure({ plugins });
        view.updateState(state.apply(closeHistory(state.tr)));
    } else {
        if (local) clearServerHistory();
        excludedRedo = 0;
        sourceByKey.clear();
        sourceRuns.clear();
        baseline = makeDocument(paragraphs);
        view.updateState(EditorState.create({ doc: baseline, plugins, selection: select?.(baseline) }));
    }
    if (commentDraft) {
        // A whole-document refresh replaces keys. Carry the anchor forward only
        // when the same paragraph can be identified unambiguously.
        const matches = (doc, text) => doc.children.filter(block => blockText(block) === text);
        const text = commentTarget && blockText(commentTarget.block);
        const candidates = commentTarget && matches(previous, text).length === 1 ? matches(baseline, text) : [];
        commentDraft.key = candidates.length === 1 && candidates[0].isTextblock ? candidates[0].attrs.key : null;
    }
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
        return node.matches('.word-repeated-header, #word-cell-edit') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_SKIP;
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

function refreshedSelection(doc, selection, protectedSelection) {
    const head = refreshPosition(doc, selection.$head);
    if (protectedSelection) return Selection.near(head);
    if (selection instanceof TextSelection) {
        return TextSelection.between(selection.empty ? head : refreshPosition(doc, selection.$anchor), head);
    }
    const saved = selection.toJSON();
    return saved.type === 'all' ? Selection.fromJSON(doc, saved) : Selection.near(head);
}

function installPeerRevision(data) {
    clearServerHistory();
    peerRefreshPending = false;
    installServerRevision(data);
}

function installServerRevision(data, local) {
    const { selection } = view.state;
    const protectedSelection = captureProtectedSelection();
    const focused = document.activeElement;
    const scroll = [document.scrollingElement ?? document.documentElement, controls.outline, byId('review-content')]
        .map(element => ({ element, top: element.scrollTop, left: element.scrollLeft }));
    const focusFallback = controls.outlineItems.contains(focused) ? controls.outline.querySelector('summary')
        : view.dom.contains(focused) || controls.tools.contains(focused) ? view.dom : null;

    useRevision(data);
    replaceSavedDocument(data.paragraphs, doc => refreshedSelection(doc, selection, protectedSelection), local);
    autosaved = false;
    saveFailure = null;
    recoveryParagraphs = undefined;
    session.setRecoveryNeeded(false);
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
    recoveryParagraphs = undefined;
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
        if (reconciling) installPeerRevision(data);
        else {
            if (data.historyReset || (savedRevision.history && !data.history)) clearServerHistory();
            const mapping = mapSavedSources(snapshot, data.paragraphs);
            if (!mapping || paragraphs.some((paragraph, index) =>
                !sameParagraphSettings(paragraph.settings, data.paragraphs[index].settings))) {
                throw Object.assign(new Error('The saved document layout changed.'), { status: 409 });
            }
            sourceByKey = mapping.blocks;
            sourceRuns = mapping.runs;
            useRevision(data);
            baseline = refreshContentsRows(snapshot, data);
        }
        autosaved = automatic;
        session.setRecoveryNeeded(false);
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
        if (session.recoveryMessage) uncertainDocument = snapshot;
        session.setRecoveryNeeded(true);
        let message = error.status === 423 ? 'The document is locked. Close any active Word session and try saving again.' : error.message;
        if (conflict) message += ' Copy your edits before reloading.';
        showNotice(session.recoveryMessage ? '' : message, { copy: true });
        return false;
    } finally {
        saving = false;
        const wasReconciling = reconciling;
        reconciling = false;
        if (wasReconciling || writeBlocked()) updateReviewControls();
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

function closeReviewPanel() {
    const pending = panelDraft();
    if (pending && !reviewing && !panelDraftChanged()) clearDraft(pending);
    showPanel(false);
    updateReviewPanel();
    review.toggle.focus({ preventScroll: true });
}

function reviewBlock(key, doc = view.state.doc) {
    let result;
    doc.forEach((block, pos) => {
        if (block.attrs.key === key) result = { block, pos };
    });
    return result;
}

function keyForSource(source) {
    for (const [key, index] of sourceByKey) if (index === source) return key;
}

function reviewNavigationBusy() {
    return reviewing || reconciling || Boolean(draft || objectDraft || commentDraft && mode !== 'viewing');
}

function reviewThread(item) {
    return reviewThreadByReply.get(item) ?? item;
}

function updateReviewNavigation() {
    const items = reviewLists[reviewFilter];
    const index = items.indexOf(reviewThread(currentReviewItem));
    const position = index >= 0 ? `${index + 1} of ${items.length}` : '';
    review.position.hidden = !position;
    if (review.position.textContent !== position) review.position.textContent = position;
    review.filter.disabled = reviewNavigationBusy();
    const disabled = !items.length || review.filter.disabled;
    review.previous.setAttribute('aria-disabled', String(disabled || index === 0));
    review.next.setAttribute('aria-disabled', String(disabled || index === items.length - 1));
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
    const anchor = reviewThread(item);
    const target = reviewBlock(keyForSource(anchor.source));
    if (!target) return;
    const doc = view.state.doc;
    const block = view.nodeDOM(target.pos);
    const location = block => [...block.querySelectorAll('[data-revision-id], [data-comment-id]')].find(node =>
        anchor.kind ? node.dataset.revisionId === anchor.id : node.dataset.commentId === anchor.id) ?? block;
    function reveal() {
        const top = Math.max(0, chrome.getBoundingClientRect().bottom) + 8;
        let bottom = document.documentElement.clientHeight - statusBar.offsetHeight;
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
    if (reviewNavigationBusy()) {
        if (panelDraft() && !reviewing) focusReviewForm();
        return;
    }
    showPanel(true);
    const filter = filterForReviewItem(item);
    if (filter !== reviewFilter) renderReviewFilter(filter, item);
    else selectReviewItem(item);
    const card = reviewCards.get(item);
    card?.focus({ preventScroll: true });
    card?.scrollIntoView?.({ block: 'nearest' });
}

function navigateReview(direction, button) {
    if (button.getAttribute('aria-disabled') === 'true') return;
    const items = reviewLists[reviewFilter];
    const current = items.indexOf(reviewThread(currentReviewItem));
    const index = current < 0 ? (direction > 0 ? 0 : items.length - 1) : current + direction;
    const item = items[index];
    selectReviewItem(item).scrollIntoView?.({ block: 'nearest' });
    showReviewLocation(item);
}

function reviewCard(item) {
    const card = element('article', '', 'review-card');
    card.tabIndex = -1;
    card.dataset.source = item.source;
    card.dataset[item.kind ? 'revisionId' : 'commentId'] = item.id;
    card.dataset.kind = item.kind ?? (item.parentId != null ? 'reply' : 'comment');
    card.setAttribute('aria-label', reviewTitle(item));
    const jump = element('button', reviewName(item), 'review-jump');
    jump.title = 'Show in document';
    jump.addEventListener('click', () => {
        if (reviewNavigationBusy()) return;
        selectReviewItem(item);
        showReviewLocation(item, true);
    });
    const author = element('div', item.author || 'Unknown author', 'review-author');
    if (item.date) author.append(element('time', reviewDate(item)));
    const heading = element('div', '', 'review-item-heading');
    heading.append(jump, author);
    card.append(heading);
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
                if (button.disabled) return;
                const key = keyForSource(item.source);
                const change = { kind, id: item.id };
                selectReviewItem(item);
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

function filterForReviewItem(item) {
    if (item.kind) return 'changes';
    return reviewFilter === 'all' || reviewThread(item).resolved ? 'all' : 'open';
}

function revisionAfterDecision({ source, start, preceding }) {
    // A decision can join this paragraph to the following one. The resolved position
    // still marks the boundary between the revisions before and after the decision.
    let remaining = preceding;
    const next = reviewLists.changes.find(item => {
        if (item.source !== source) return item.source > source;
        if (item.start !== start) return item.start > start;
        return remaining-- === 0;
    });
    return next ?? reviewLists.changes.at(-1);
}

function reviewDecisionPosition(source, id) {
    const reviewRevisions = reviewLists.changes;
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

function findReviewItem(items, previous) {
    if (!previous) return;
    const matches = items.filter(item => item.id === previous.id && item.kind === previous.kind);
    return matches.find(item => item.source === previous.source) ?? (matches.length === 1 ? matches[0] : undefined);
}

function renderReviews({ decision, newComment } = {}) {
    const focused = document.activeElement;
    const focusedCard = focused?.closest('.review-card');
    const focusedItem = focusedCard && [...reviewCards].find(([, card]) => card === focusedCard)?.[0];
    const lastThread = reviewThread(currentReviewItem);
    const lastIndex = reviewLists[reviewFilter].indexOf(lastThread);
    const items = [...reviewsBySource.values()].flat().sort((a, b) => a.source - b.source || a.start - b.start);
    const comments = items.filter(item => !item.kind);
    const commentIds = new Set(comments.map(item => item.id));
    const replies = new Map();
    const threads = [];
    for (const item of comments) {
        if (!commentIds.has(item.parentId)) {
            threads.push(item);
            continue;
        }
        if (!replies.has(item.parentId)) replies.set(item.parentId, []);
        replies.get(item.parentId).push(item);
    }
    reviewRepliesByThread = new Map();
    reviewThreadByReply = new Map();
    for (const thread of threads) {
        const members = [...(replies.get(thread.id) ?? [])];
        for (const reply of members) {
            reviewThreadByReply.set(reply, thread);
            members.push(...(replies.get(reply.id) ?? []));
        }
        reviewRepliesByThread.set(thread, members);
    }

    reviewLists = {
        changes: items.filter(item => item.kind),
        open: threads.filter(item => !item.resolved),
        all: threads,
    };
    const count = reviewLists.changes.length + threads.length;
    review.count.textContent = count || '';
    review.navigation.hidden = !count;
    updateReviewPanel();
    const labels = { changes: 'Changes', open: 'Open comments', all: 'All comments' };
    for (const option of review.filter.options) {
        const total = reviewLists[option.value].length;
        option.textContent = `${labels[option.value]} (${total})`;
        option.disabled = !total;
    }

    let filter = newComment ? filterForReviewItem(newComment) : reviewFilter;
    if (!reviewLists[filter].length) {
        if (filter === 'open' && threads.length) filter = 'all';
        else if (reviewLists.changes.length) filter = 'changes';
        else if (reviewLists.open.length) filter = 'open';
        else filter = threads.length ? 'all' : 'changes';
    }
    let selected = newComment ?? (decision ? revisionAfterDecision(decision)
        : findReviewItem(items, currentReviewItem) ?? findReviewItem(items, lastThread));
    if ((!selected || !reviewLists[filter].includes(reviewThread(selected))) && lastIndex >= 0) {
        selected = reviewLists[filter][Math.min(lastIndex, reviewLists[filter].length - 1)];
    }
    renderReviewFilter(filter, selected);

    if (!reviewing && !review.panel.hidden && (focusedItem || !count && review.navigation.contains(focused))) {
        const card = reviewCards.get(findReviewItem(items, focusedItem));
        const replacement = focused.dataset.reviewAction
            ? card?.querySelector(`[data-review-action="${focused.dataset.reviewAction}"]:enabled`)
            : focused.classList.contains('review-jump') ? card?.querySelector('.review-jump:enabled') : card;
        (replacement ?? card ?? reviewCards.get(currentReviewItem) ?? byId('review-heading')).focus({ preventScroll: true });
    }
}

function renderReviewFilter(filter, selected) {
    reviewFilter = filter;
    review.filter.value = filter;
    const unit = filter === 'changes' ? 'change' : 'thread';
    for (const [button, label] of [[review.previous, 'Previous ' + unit], [review.next, 'Next ' + unit]]) {
        button.setAttribute('aria-label', label);
        button.title = label;
    }
    const cards = document.createDocumentFragment();
    reviewCards = new Map();
    function append(item) {
        const card = reviewCard(item);
        reviewCards.set(item, card);
        cards.append(card);
    }
    for (const item of reviewLists[filter]) {
        const replies = reviewRepliesByThread.get(item) ?? [];
        append(item);
        replies.forEach(reply => append(reply));
    }
    review.items.replaceChildren(cards);
    selectReviewItem(reviewCards.has(selected) ? selected : undefined);
    updateReviewCardControls();
}

function updateReviewCardControls() {
    const busy = reviewNavigationBusy();
    for (const button of review.items.querySelectorAll('.review-jump')) button.disabled = busy;
    for (const button of review.items.querySelectorAll('[data-review-action]')) button.disabled = busy || writeBlocked();
}

function updateCommentButton() {
    review.comment.disabled = !canReview || mode === 'viewing' || reviewing ||
        (commentDraft ? Boolean(objectDraft) : !documentDetails?.hasParagraph || reviewNavigationBusy() || writeBlocked());
    review.comment.setAttribute('aria-label', commentDraft ? 'Resume comment draft' : 'Add comment');
}

function updateReviewControls() {
    const reviewBusy = reviewing || Boolean(draft || commentDraft);
    const busy = reviewing || reconciling || Boolean(draft || objectDraft);
    if (reviewBusy || objectDraft || paragraphDialog.open) window.addEventListener('beforeunload', warnAboutDraft);
    else window.removeEventListener('beforeunload', warnAboutDraft);
    // Keep body text editable while a panel holds a draft. Freeze it while
    // installing an object edit, which replaces the entire document.
    canEdit = allowEditing && mode === 'editing' && !reviewing && !reconciling && !draft &&
        objectDraft?.kind !== 'text' && objectDraft?.action !== 'caption' && !objectDraft?.saving;
    if (!canEdit && byId(objectMenuId)) window.CellBridgeMenu.close();
    document.body.dataset.mode = mode;
    review.mode.value = mode;
    review.mode.disabled = busy || (!canReview && !allowEditing);
    updateCommentButton();
    updateReviewNavigation();
    if (!inlineDraft()) controls.copy.textContent = objectDraft?.kind === 'text' ? 'Copy table draft' : 'Copy document text';
    updateReviewCardControls();
    if (inlineDraft()) updateDraft();
    updateReviewPanel();
    if (!view) return;
    view.setProps({ editable: editorIsEditable });
    updateToolbar();
    updateFindControls();
    if (objectDraft?.kind === 'text' || objectDraft?.action === 'caption') updateObjectControls();
    else updateSaveStatus();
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
    controls.copy.textContent = `Copy suggested ${suggestionLabel()}`;
    suggestion.submit.disabled = reviewing || writeBlocked() || view.composing ||
        suggestionText(suggestedBlocks(view.state.doc)) === draft.initial;
    suggestion.cancel.disabled = reviewing;
}

function panelDraft() {
    return commentDraft ?? (inlineDraft() ? undefined : draft);
}

function panelDraftChanged() {
    const pending = panelDraft();
    return Boolean(pending && review.input.value !== pending.initial);
}

function commentAnchor() {
    if (!commentDraft) return;
    const target = reviewBlock(commentDraft.key, inlineDraft() ? draft.originalState.doc : view.state.doc);
    if (!target?.block.isTextblock) return;
    const { change, anchorText, wholeParagraph } = commentDraft;
    const text = blockText(target.block);
    if (wholeParagraph) return { ...target, start: 0, length: text.length };
    if (text === anchorText) return { ...target, start: change.start, length: change.length };
    const quote = anchorText.slice(change.start, change.start + change.length);
    const start = text.indexOf(quote);
    if (start >= 0 && text.lastIndexOf(quote) === start && anchorText.indexOf(quote) === anchorText.lastIndexOf(quote)) {
        return { ...target, start, length: change.length };
    }
}

function updateReviewPanel() {
    const pending = panelDraft();
    const changed = panelDraftChanged();
    const writable = canReview && mode !== 'viewing';
    review.summary.hidden = Boolean(pending) || !review.navigation.hidden;
    const tuckedAway = changed && review.panel.hidden;
    review.toggle.toggleAttribute('data-draft', tuckedAway);
    review.toggle.title = tuckedAway ? 'Review (draft kept)' : 'Review';
    if (tuckedAway) review.toggle.setAttribute('aria-label', 'Review, draft kept');
    else review.toggle.removeAttribute('aria-label');
    if (!pending) return;
    const { change } = pending;
    const value = review.input.value;
    const anchor = commentAnchor();
    const message = !commentDraft ? '' : inlineDraft() ? 'Submit or cancel the suggestion before sending this comment.'
        : !anchor ? 'The comment anchor changed. Copy your draft to a new comment.' : '';
    if (anchor && commentDraft.wholeParagraph) {
        const text = blockText(anchor.block);
        if (review.context.textContent !== text) review.context.textContent = text;
        review.context.hidden = !text;
    }
    if (review.draftNote.textContent !== message) review.draftNote.textContent = message;
    review.draftNote.hidden = !message;
    review.input.readOnly = reviewing || !writable;
    review.cancel.disabled = reviewing;
    review.submit.disabled = reviewing || !writable || writeBlocked() || Boolean(message || objectDraft) ||
        !changed || (['comment', 'reply'].includes(change.kind) && !value.trim());
}

function focusDraft() {
    if (inlineDraft()) view.focus();
    else focusReviewForm();
}

function focusReviewForm() {
    showPanel(true);
    updateReviewPanel();
    review.input.focus();
    review.form.scrollIntoView?.({ block: 'nearest' });
}

function beginDraft(key, change, item, wholeParagraph) {
    if (reviewing || reconciling || !canReview || mode === 'viewing' || writeBlocked()) return;
    if (draft) return focusDraft();
    const target = reviewBlock(key);
    if (!target) return;
    const original = blockText(target.block);
    const initial = change.kind === 'editInsertion' ? item.text : '';
    const pending = { key, change, initial };
    if (change.kind === 'comment') commentDraft = { ...pending, anchorText: original, wholeParagraph };
    else draft = pending;
    const labels = {
        editInsertion: 'Edit insertion', reply: 'Reply', comment: 'Add comment',
    };
    byId('review-label').textContent = labels[change.kind];
    review.context.textContent = item ? item.text : original.slice(change.start, change.start + change.length);
    review.context.hidden = !review.context.textContent;
    review.input.value = initial;
    review.form.hidden = false;
    if (!saveFailure) showNotice();
    updateReviewControls();
    focusDraft();
    if (change.kind === 'editInsertion') review.input.select();
}

function clearDraft(pending = draft) {
    const originalState = pending.originalState;
    const query = originalState && searchKey.getState(view.state).query;
    if (pending === commentDraft) commentDraft = null;
    else draft = null;
    if (originalState) {
        suggestion.actions.hidden = true;
        view.updateState(originalState);
        if (searchKey.getState(originalState).query !== query) dispatchSearch({ query }, false);
    } else {
        review.form.hidden = true;
        review.input.value = '';
    }
    updateReviewControls();
}

function addComment() {
    if (review.comment.disabled) return;
    if (commentDraft) return focusReviewForm();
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
    const wholeParagraph = $from.pos === $to.pos;
    const start = wholeParagraph ? 0 : $from.parentOffset;
    const length = wholeParagraph ? $from.parent.content.size : $to.pos - $from.pos;
    beginDraft($from.parent.attrs.key, { kind: 'comment', start, length }, undefined, wholeParagraph);
}

function objectEditsAvailable() {
    return mode === 'editing' && allowEditing && savedRevision.canWrite !== false && !writeBlocked();
}

function authoringCell(element) {
    const cell = element.closest('td, th');
    return cell?.matches('[data-word-cell]') && cell.closest('table') === element.closest('table') &&
        !cell.closest('[inert]') ? cell : null;
}

function canResizeCell(cell, column) {
    // A merged cell can span several columns or rows. Page splits also
    // add display-only height to rows.
    return column ? cell.colSpan === 1 : cell.rowSpan === 1 && !cell.closest('.word-split-row, .word-merged-row');
}

function tableSeparator(event) {
    if (!canEdit || writeBlocked() || objectDraft || view.composing || paragraphDialog.open ||
        event.target.closest('.word-picture-handle')) return;
    let cell = authoringCell(event.target);
    if (!cell) return;
    const rect = cell.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    const x = event.clientX - rect.left, y = event.clientY - rect.top;
    const dx = Math.min(4, rect.width / 4), dy = Math.min(4, rect.height / 4);
    // Either side of an internal separator belongs to the preceding track.
    const column = rect.width - x <= dx || x <= dx && Number(cell.dataset.column) > 0;
    if (column && x <= dx) {
        const previous = cell.previousElementSibling;
        if (Number(previous?.dataset.column) + 1 !== Number(cell.dataset.column)) return;
        cell = previous;
    } else if (!column && y <= dy) {
        const previous = cell.closest('table').rows[cell.parentElement.rowIndex - 1];
        cell = previous?.querySelector(`:scope > [data-word-cell][data-column="${cell.dataset.column}"]`);
    } else if (!column && rect.height - y > dy) return;
    if (cell && canResizeCell(cell, column)) return { cell, column };
}

function tableZoom(cell) {
    return cell.currentCSSZoom ?? (parseFloat(document.documentElement.style.getPropertyValue('--zoom')) || 1);
}

function bindTableResize(node, dom) {
    let dragging = false;
    const cursor = edge => {
        const value = edge ? edge.column ? 'column' : 'row' : undefined;
        if (value === dom.dataset.resize) return;
        if (value) dom.dataset.resize = value;
        else delete dom.dataset.resize;
    };
    dom.addEventListener('pointerleave', () => { if (!dragging) cursor(); });
    dom.addEventListener('pointermove', event => {
        if (!dragging) cursor(!event.buttons && tableSeparator(event));
    });
    dom.addEventListener('pointerdown', event => {
        if (dragging || event.button !== 0 || event.isPrimary === false) return;
        const edge = tableSeparator(event);
        if (!edge) return;
        event.preventDefault();
        const { cell, column } = edge;
        const rect = cell.getBoundingClientRect();
        const bounds = cell.closest('table').getBoundingClientRect();
        const guide = document.createElement('div');
        guide.className = 'word-resize-guide';
        Object.assign(guide.style, column
            ? { left: rect.right + 'px', top: bounds.top + 'px', height: bounds.height + 'px' }
            : { top: rect.bottom + 'px', left: bounds.left + 'px', width: bounds.width + 'px' });
        const axis = column ? 'clientX' : 'clientY';
        const start = event[axis], zoom = tableZoom(cell);
        const extent = column ? rect.width : rect.height;
        const listeners = new AbortController();
        const options = { signal: listeners.signal, capture: true };
        // Keep both clicks on the hit cell even when its left edge edits the previous column.
        event.target.closest('td, th').setPointerCapture(event.pointerId);
        dragging = true;
        cursor(edge);
        document.body.append(guide);
        const stop = () => {
            listeners.abort();
            guide.remove();
            dragging = false;
            cursor();
        };
        window.addEventListener('blur', stop, { signal: listeners.signal });
        document.addEventListener('keydown', key => {
            if (key.key !== 'Escape') return;
            key.preventDefault();
            key.stopPropagation();
            stop();
        }, options);
        document.addEventListener('pointermove', move => {
            if (move.pointerId !== event.pointerId) return;
            const delta = move[axis] - start;
            guide.style.translate = column ? `${delta}px 0` : `0 ${delta}px`;
        }, options);
        const finish = end => {
            if (end.pointerId !== event.pointerId) return;
            stop();
            const delta = end[axis] - start;
            if (end.type === 'pointerup' && Math.abs(delta) >= 3 && zoom === tableZoom(cell))
                void resizeTable(node, cell, column, (extent + delta) / zoom);
        };
        for (const type of ['pointerup', 'pointercancel', 'lostpointercapture'])
            document.addEventListener(type, finish, options);
    });
    dom.addEventListener('dblclick', event => {
        const edge = tableSeparator(event);
        if (!edge || event.button !== 0) return;
        event.preventDefault();
        void resizeTable(node, edge.cell, edge.column);
    });
}

function fitTableSize(cell, column) {
    // Measure formatted content outside the zoomed paper and fixed grid.
    // Rows retain their current wrapping, columns use unwrapped content.
    const host = document.createElement('div');
    host.className = 'ProseMirror word-fit-measure';
    const content = host.appendChild(document.createElement('div'));
    content.className = 'word-table';
    const axis = column ? 'column' : 'row';
    const selector = `[data-table-index="${cell.dataset.tableIndex}"][data-${axis}="${cell.dataset[axis]}"]`;
    for (const item of cell.closest('table').querySelectorAll(selector)) {
        if (!canResizeCell(item, column) || item.closest('[inert]')) continue;
        const copy = item.cloneNode(true);
        copy.style.width = column ? 'max-content' : item.getBoundingClientRect().width / tableZoom(item) + 'px';
        copy.querySelectorAll('.word-row-extension').forEach(extension => extension.remove());
        content.append(copy);
    }
    document.body.append(host);
    try {
        return Math.max(...Array.from(content.children, item => item.getBoundingClientRect()[column ? 'width' : 'height']));
    } finally {
        host.remove();
    }
}

function tableWidthLimit(grid, table, rendered, scale) {
    // When max-width already applies, the rendered table measures the
    // available space directly, including inside a padded parent cell.
    if (table.fixedLayout && table.width?.unit === 'twips' && rendered < table.width.value - 1) return rendered;
    const container = grid.parentElement;
    if (!container.matches('td, th')) return container.getBoundingClientRect().width * scale;
    const style = getComputedStyle(container);
    return 15 * (container.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight));
}

function tableColumnTwips({ cell, table, column }, pixels, autoFit, otherWidths) {
    const width = pixels * 15;
    const grid = cell.closest('table');
    const bounds = grid.getBoundingClientRect();
    if (!bounds.width || !table.columns.every(value => value > 0)) return width;

    const scale = 15 / tableZoom(cell);
    const rendered = bounds.width * scale;
    const limit = tableWidthLimit(grid, table, rendered, scale);
    if (!(limit > 0)) return width;

    // Saving fixes the table at the sum of its columns. At max-width all
    // columns scale together. Drag targets the divider, AutoFit just the cell.
    const before = autoFit ? 0 : table.columns.slice(0, column).reduce((sum, value) => sum + value, 0);
    const remaining = otherWidths - before;
    let desired = width;
    if (!autoFit) {
        desired += (cell.getBoundingClientRect().left - bounds.left) * scale;
        if (table.align === 'center') {
            desired += (limit - rendered) / 2;
            if (desired + remaining <= limit) return 2 * desired + remaining - limit - before;
        }
    }
    if (desired + remaining <= limit) return desired - before;
    if (!remaining) return rendered >= limit ? table.columns[column] : limit - before;
    // desired / limit = (before + newWidth) / (otherWidths + newWidth).
    return desired >= limit ? 31_680 : desired * remaining / (limit - desired) - before;
}

async function resizeTable(node, cell, column, pixels) {
    if (!canEdit || writeBlocked() || objectDraft || view.composing || paragraphDialog.open ||
        !view.dom.contains(cell) || !authoringCell(cell) || !canResizeCell(cell, column)) return;
    const target = tableCellTarget(node, cell);
    if (!target || !sameObjectLayout(target.layout, sourceByKey.get(target.key))) return;
    const autoFit = pixels == null;
    if (autoFit) {
        pixels = fitTableSize(cell, column);
        if (!(pixels > 0)) return;
    }
    const { table, key } = target;
    const otherWidths = column ? table.columns.reduce((sum, width, index) =>
        sum + (index === target.column ? 0 : width || 0), 0) : 0;
    // 1,440 twips per inch at 96 CSS pixels per inch. Word limits the whole table width.
    const requested = column ? tableColumnTwips(target, pixels, autoFit, otherWidths) : pixels * 15;
    const twips = Math.min(31_680 - otherWidths, Math.max(20, Math.round(requested)));
    if (twips < 20 || twips === (column ? table.columns[target.column] : table.rows[target.row].heightTwips)) return;
    const tableEdit = { kind: column ? 'columnWidth' : 'rowHeight', row: target.row, column: target.column, size: twips / 20 };
    if (table.tableIndex) tableEdit.tableIndex = table.tableIndex;
    const pending = { kind: 'layout', key, target };
    let data;
    reviewing = true;
    updateReviewControls();
    try {
        data = await saveAuthoring(pending, { tableEdit });
        objects.status.textContent = 'Table layout saved.';
    } catch (error) {
        // A failed paragraph flush has already shown its recovery actions.
        if (dirty() && saveFailure) return;
        if (error.status === 409) {
            saveFailure = { conflict: true };
            showNotice('The document changed on the server. Reopen the document to continue editing.');
        } else showNotice(session.recoveryMessage ? '' : error.message);
    } finally {
        reviewing = false;
        updateReviewControls();
    }
    if (data) focusAuthoredBlock(pending, tableEdit, data);
}

function openObjectMenu(node, event) {
    const menu = window.CellBridgeMenu;
    const element = event.target;
    if (!menu || !canEdit || writeBlocked() || objectDraft || view.composing || event.defaultPrevented ||
        !(element instanceof Element) || element.isContentEditable ||
        element.closest('a, [data-word-link], [inert], input, textarea, select') ||
        document.getSelection()?.toString()) return;

    const context = objectCommands(node, element);
    if (context) menu.open({ ...context, event, id: objectMenuId });
}

function objectCommands(node, element, forPalette = false) {
    const reference = element.closest('[data-word-reference]');
    if (reference) {
        const kind = reference.dataset.wordReference;
        const items = [referenceAction(node, reference)];
        if (kind === 'entry') items.push({ label: 'Manage table of contents', submenu: true,
            run: () => openReference(reference, node, 'contents') });
        return { anchor: reference, label: 'References', items };
    }
    const picture = element.closest('img');
    if (picture && picture.dataset.objectEdit !== 'picture') return;
    const cell = authoringCell(element);
    const clickedCell = element.closest('td, th');
    const paragraph = element.closest('p, h1, h2, h3, blockquote');
    const textInCell = clickedCell?.closest('table') === element.closest('table')
        ? clickedCell?.querySelector(':scope > [data-object-edit="text"]') : null;
    const text = paragraph ? paragraph.closest('[data-object-edit="text"]') : textInCell;
    const anchor = picture || (paragraph && text) || cell || text;
    if (!anchor || !view.dom.contains(anchor)) return;
    const { key, layout } = node.attrs;
    if (!sameObjectLayout(layout, sourceByKey.get(key))) return;
    const revision = savedRevision;
    const run = command => () => {
        if (revision !== savedRevision || !view.dom.contains(anchor) ||
            !canEdit || writeBlocked() || objectDraft || view.composing) return;
        if (cell) selectTableCell(node, cell);
        command();
    };

    const items = [];
    if (picture) {
        items.push({ id: 'word-picture-properties', label: 'Picture properties', submenu: true,
            aliases: 'image resize dimensions alt text rename alignment',
            run: run(() => openObjectEdit(node, picture)) });
        items.push({ id: 'word-replace-picture', label: 'Replace picture', aliases: 'change image photo', run: run(() => {
            openObjectEdit(node, picture);
            if (objectDraft?.trigger !== picture) return;
            authoring.file.focus();
            authoring.file.click();
        }) });
    } else {
        if (text) items.push({ id: 'word-edit-cell', label: 'Edit cell text', aliases: 'table', run: run(() => openObjectEdit(node, text)) });
        if (text && cell) items.push(null);
        if (cell) {
            const showLayout = action => {
                if (selectedTableCell?.cell === cell) openAuthoring('layout', cell, action);
            };
            const unavailable = unavailableTableActions(tableCellTarget(node, cell));
            const actions = forPalette ? tableActions.keys() : tableStructureActions;
            for (const action of actions) {
                const label = tableActionLabel(action);
                const aliases = label.replace('Insert', 'Add').replace('Delete', 'Remove').replace('fill', 'shading background') +
                    (action === 'rowCantSplit' ? ' allow split break across pages' : action === 'cellMargins' ? ' padding' : '');
                items.push({ id: 'word-table-' + action, label, aliases: 'table ' + aliases, submenu: !directTableAction(action),
                    destructive: action.startsWith('delete'), title: unavailable[action] || undefined,
                    disabled: Boolean(unavailable[action]), reason: unavailable[action] || undefined,
                    run: run(() => showLayout(action)) });
            }
            for (const column of [true, false]) {
                if (canResizeCell(cell, column)) items.push({
                    id: column ? 'word-fit-column' : 'word-fit-row', aliases: 'table auto fit resize',
                    label: column ? 'AutoFit column' : 'AutoFit row',
                    run: run(() => resizeTable(node, cell, column)),
                });
            }
            if (!forPalette) items.push(null, { label: 'Table layout', run: run(() => showLayout()) });
        }
        if (node.attrs.layout?.table) {
            const name = element.closest('table table') ? 'outer table' : 'table';
            items.push(null, { id: 'word-paragraph-below-table', label: 'Add paragraph below ' + name,
                aliases: 'insert text after table', run: run(() => addTableParagraph(node, 'down')) });
        }
    }
    return { anchor, label: picture ? 'Picture' : 'Table cell', items };
}

function tableCellTarget(node, cell) {
    const { key, layout } = node.attrs;
    const { row, column, tableIndex } = cell.dataset;
    const table = Array.from(tableLayouts(layout?.table)).find(item => (item.tableIndex ?? 0) === Number(tableIndex));
    if (!table?.canEditStructure) return;
    return { cell, key, layout, table, row: Number(row), column: Number(column) };
}

function selectTableCell(node, cell) {
    if (!canEdit || writeBlocked() || selectedTableCell?.cell === cell) return;
    const target = tableCellTarget(node, cell);
    if (!target) return;
    clearTableCell();
    selectedTableCell = target;
    cell.classList.add('word-cell-selected');
    updateAuthoringToolbar();
}

function clearTableCell() {
    selectedTableCell?.cell.classList.remove('word-cell-selected');
    selectedTableCell = null;
}

function updateAuthoringToolbar() {
    const enabled = canEdit && !writeBlocked() && !objectDraft;
    references.options.disabled = references.button.disabled = !enabled || !objectEditsAvailable();
    pageSetup.button.disabled = !enabled || !pageSetupAvailable();
    authoring.insertTable.disabled = authoring.insertPicture.disabled = !enabled;
    const hasCell = Boolean(selectedTableCell && view.dom.contains(selectedTableCell.cell) &&
        sameObjectLayout(selectedTableCell.layout, sourceByKey.get(selectedTableCell.key)));
    const editingCell = objectDraft?.kind === 'text' && objectDraft.cell === selectedTableCell?.cell;
    const canSwitch = editingCell && cellWritable(objectDraft);
    authoring.layout.disabled = !hasCell || !(enabled || canSwitch);
    authoring.cellLayout.hidden = !hasCell || !enabled;
}

function positionCellActions() {
    if (objectDraft?.kind !== 'text') return;
    const viewport = window.visualViewport;
    if (!viewport) return;
    const { style } = cellEdit.actions;
    const bottom = document.documentElement.clientHeight - viewport.offsetTop - viewport.height;
    style.setProperty('--word-cell-viewport-bottom', `${Math.max(0, bottom)}px`);
    style.setProperty('--word-cell-viewport-left', `${viewport.offsetLeft}px`);
    style.setProperty('--word-cell-viewport-width', `${viewport.width}px`);
}

function resizeCellEditor(pending) {
    const { input } = cellEdit;
    const { clientWidth, value } = input;
    if (clientWidth === pending.inputWidth && value === pending.inputValue) return;
    pending.inputWidth = clientWidth;
    pending.inputValue = value;
    const originalHeight = clientWidth === pending.originalWidth ? pending.originalHeight : 0;
    if (originalHeight && value === pending.initial.text) {
        input.style.height = `${originalHeight}px`;
        return;
    }
    const style = getComputedStyle(input);
    const border = (parseFloat(style.borderTopWidth) || 0) + (parseFloat(style.borderBottomWidth) || 0);
    input.style.height = '0px';
    const height = Math.max(originalHeight, input.scrollHeight + border);
    input.style.height = height ? `${height}px` : '';
}

function insertionAnchor() {
    if (view.dom.contains(selectedTableCell?.cell)) return { key: selectedTableCell.key };
    const { doc, selection: { $to, empty } } = view.state;
    // Paragraphs contain only text, so ProseMirror and the Word edit use
    // the same UTF-16 offsets even across formatted runs.
    if (empty && $to.parent.type === schema.nodes.paragraph && $to.parentOffset < $to.parent.content.size) {
        return { key: $to.parent.attrs.key, offset: $to.parentOffset, anchorText: blockText($to.parent) };
    }
    const index = $to.index(0) - ($to.depth === 0 ? 1 : 0);
    return { key: doc.maybeChild(Math.max(0, index))?.attrs.key };
}

function insertionMoved(pending) {
    const current = insertionAnchor();
    return current.key !== pending.key || current.offset !== pending.offset || current.anchorText !== pending.anchorText;
}

function openAuthoring(kind, trigger, action = '') {
    if (!canEdit || writeBlocked() || objectDraft || paragraphDialog.open || view.composing) return;
    const target = kind === 'layout' ? selectedTableCell : null;
    if (kind === 'layout' && (!target || !view.dom.contains(target.cell) ||
        !sameObjectLayout(target.layout, sourceByKey.get(target.key)))) return;
    const anchor = target ? { key: target.key } : insertionAnchor();
    const anchorIndex = view.state.doc.children.findIndex(block => block.attrs.key === anchor.key);
    const unavailableActions = target ? unavailableTableActions(target) : null;
    if (unavailableActions?.[action]) return;
    showAuthoringDialog({ kind, trigger, target, ...anchor, anchorIndex, action, unavailableActions, authoring: true });
}

function unavailableTableActions({ table, cell, row, column }) {
    const index = table.tableIndex ?? 0;
    const cellsWithTables = Array.from(cell.closest('table').querySelectorAll(`[data-table-index="${index}"]:not([inert] *)`))
        .filter(cell => cell.querySelector(':scope > .word-table'));
    const nested = 'Contains a nested table.';
    return {
        rowHeader: table.rows.slice(0, row).some(previous => !previous.header) &&
            'Repeat the preceding rows as headers first.',
        deleteTable: cellsWithTables.length !== 0 && nested,
        deleteRow: table.rows.length <= 1 ? 'Keep at least one row.' :
            cellsWithTables.some(cell => Number(cell.dataset.row) === row) && nested,
        deleteColumn: table.columns.length <= 1 ? 'Keep at least one column.' : cellsWithTables.some(cell =>
            column >= Number(cell.dataset.column) && column < Number(cell.dataset.column) + cell.colSpan) && nested,
        insertNested: table.canInsertNestedTable !== true && 'This table does not support nested tables.',
        split: cell.rowSpan < 2 && cell.colSpan < 2 && 'Select a merged cell.',
        merge: (cellsWithTables.includes(cell) || cell.rowSpan > 1 || cell.colSpan > 1 ||
            (table.rows.length - row < 2 && table.columns.length - column < 2)) &&
            'Select an unmerged cell with space below or to the right and no nested table.',
    };
}

function directTableAction(action) {
    // The server records an undo step for each table edit, including the first
    // edit after opening a document. Confirm deletions if Undo is unavailable.
    return tableStructureActions.includes(action) && (!action.startsWith('delete') ||
        canReview && !peerRefreshPending && !commentDraft && !linkDialog.open);
}

async function submitDirectAuthoring(pending) {
    if (objects.dialog.open) objects.dialog.close();
    await submitObjectEdit();
    if (objectDraft !== pending) return;
    // A failed save or a moved insertion point leaves a draft for retry or recovery.
    openObjectPanel(pending.target?.cell ?? pending.trigger);
    objects.cancel.focus();
}

function showAuthoringDialog(pending) {
    const { kind, target } = pending;
    const upload = kind === 'upload';
    objects.pictureFields.hidden = true;
    authoring.tableFields.hidden = upload;
    showPicturePicker(kind);
    authoring.context.textContent = target
        ? `${target.table.tableIndex ? 'Nested table, row' : 'Row'} ${target.row + 1}, column ${target.column + 1}` : '';
    objects.error.textContent = objects.status.textContent = '';
    objectDraft = pending;
    updateAuthoringFields();
    updateReviewControls();
    updateObjectControls();
    objects.dialog.classList.toggle('word-layout-dialog', kind === 'layout');
    if (upload) {
        authoring.file.click();
        return;
    }
    if (directTableAction(pending.action)) {
        void submitDirectAuthoring(pending);
        return;
    }
    openObjectPanel(target?.cell ?? pending.trigger);
    if (kind === 'layout') {
        focusTableLayout();
    } else {
        authoring.rows.focus();
        authoring.rows.select();
    }
}

function updateAuthoringFields() {
    const { kind, target, action } = objectDraft;
    const layout = kind === 'layout';
    const choosing = layout && !action;
    authoring.palette.hidden = !choosing;
    authoring.back.hidden = !layout || !action;
    objects.title.textContent = layout ? tableActionLabel(action) ?? 'Table layout'
        : kind === 'insertTable' ? 'Insert table' : 'Insert picture';
    if (layout) {
        objects.dialog.setAttribute('aria-describedby', 'word-table-context');
    }
    const insert = kind === 'insertTable' || action === 'insertNested';
    authoring.grid.hidden = !insert && action !== 'merge';
    authoring.grid.toggleAttribute('data-table-picker', insert);
    const padding = action === 'cellPadding';
    authoring.sizeField.hidden = !padding && action !== 'rowHeight' && action !== 'columnWidth';
    authoring.colorField.hidden = action !== 'fill' && action !== 'border';
    const table = target?.table;
    const columns = table?.columns.length ?? 0;
    const rows = table?.rows.length ?? 0;
    authoring.help.textContent = '';
    if (action === 'deleteTable') authoring.help.textContent = 'Delete this table and all its contents?';
    if ((action === 'deleteRow' || action === 'deleteColumn') && !directTableAction(action))
        authoring.help.textContent = 'Undo is unavailable. Delete this ' + (action === 'deleteRow' ? 'row' : 'column') + ' and its contents?';
    if (insert || action === 'merge') {
        authoring.rows.max = insert ? '512' : rows - target.row;
        authoring.columns.max = insert ? '128' : columns - target.column;
        authoring.rows.value = insert ? 3 : Number(authoring.columns.max) === 1 ? 2 : 1;
        authoring.columns.value = insert ? 3 : Math.min(2, Number(authoring.columns.max));
        if (!insert) authoring.help.textContent = 'The selection starts at this cell and extends down and right.';
    }
    if (!authoring.sizeField.hidden) {
        const height = action === 'rowHeight';
        authoring.sizeLabel.textContent = padding ? 'Cell padding (pt)' : height ? 'Row height (pt)' : 'Column width (pt)';
        const twips = height ? table.rows[target.row].heightTwips : table.columns[target.column];
        authoring.size.min = padding ? '0' : '1';
        authoring.size.value = padding ? 7.2 : twips ? twips / 20 : height ? 24 : 72;
        if (padding) authoring.help.textContent = 'Sets the default padding for every cell in the table.';
    }
    if (!authoring.colorField.hidden) {
        const fill = action === 'fill';
        authoring.colorLabel.textContent = fill ? 'Fill color' : 'Border color';
        authoring.color.value = fill ? '#dbeafe' : '#334155';
    }
    authoring.rowSetting.parentElement.hidden = action !== 'rowHeader' && action !== 'rowCantSplit';
    authoring.tableAlign.parentElement.hidden = action !== 'tableAlign';
    authoring.cellVerticalAlign.parentElement.hidden = action !== 'cellVerticalAlign';
    authoring.margins.hidden = action !== 'cellMargins';
    if (!layout) return;

    const row = table.rows[target.row];
    // The projected cells and DOM omit occupied columns under vertical merges.
    const cell = row.cells[target.cell.cellIndex];
    if (!authoring.rowSetting.parentElement.hidden) {
        const header = action === 'rowHeader';
        authoring.rowLabel.textContent = header ? 'Repeat this row at the top of each page' : 'Prevent page breaks inside this row';
        authoring.rowSetting.checked = Boolean(header ? row.header : row.cantSplit);
        if (header && table.rows[target.row + 1]?.header)
            authoring.help.textContent = 'Turning this off also stops later rows from repeating.';
    }
    if (action === 'tableAlign') authoring.tableAlign.value = table.align ?? 'left';
    if (action === 'cellVerticalAlign') authoring.cellVerticalAlign.value = cell.verticalAlign ?? 'top';
    if (action === 'cellMargins') {
        authoring.help.textContent = 'Only changed sides of this cell will be saved.';
        for (const [side, input] of Object.entries(cellMargins)) {
            const twips = cell.padding?.[side];
            input.required = twips != null;
            input.value = twips == null ? '' : twips / 20;
        }
    }
    objectDraft.initialFields = new Map([...authoring.tableFields.querySelectorAll('input, select')]
        .filter(input => !input.closest('[hidden]'))
        .map(input => [input, tableFieldValue(input)]));
}

function tableFieldValue(input) {
    if (input.type === 'number' && input.value !== '') return String(input.valueAsNumber);
    return input.type === 'checkbox' ? String(input.checked) : input.value;
}

function tableFieldsChanged(pending) {
    for (const [input, initial] of pending.initialFields) {
        if (tableFieldValue(input) !== initial) return true;
    }
    return false;
}

function tableActionLabel(action) {
    const button = tableActions.get(action);
    return button?.getAttribute('aria-label') ?? button?.textContent;
}

function focusTableLayout(previousAction) {
    const focus = objectDraft.action
        ? [...objectDraft.initialFields.keys(), objects.apply].find(input => !input.disabled)
        : tableActions.get(previousAction) ?? authoring.palette.querySelector('button:enabled');
    (focus && !focus.disabled ? focus : objects.cancel).focus();
}

function setTableAction(action) {
    if (objectDraft?.kind !== 'layout' || objectDraft.saving || objectDraft.stale ||
        writeBlocked() || view.composing || objectDraft.unavailableActions[action]) return;
    const previousAction = objectDraft.action;
    objectDraft.action = action;
    objectDraft.saveFailed = false;
    objects.error.textContent = '';
    updateAuthoringFields();
    updateObjectControls();
    if (directTableAction(action)) {
        void submitDirectAuthoring(objectDraft);
        return;
    }
    objects.dialog.scrollTop = 0;
    focusTableLayout(previousAction);
}

const pictureUploadLimit = Math.floor(1.4 * 1024 * 1024);

function showPicturePicker(kind) {
    const replacing = kind === 'picture';
    const inserting = kind === 'upload';
    authoring.uploadFields.hidden = !(replacing || inserting);
    authoring.fileLabel.textContent = replacing ? 'Change picture' : 'Picture file';
    authoring.file.value = authoring.alt.value = '';
    authoring.resetPicture.hidden = true;
    authoring.replacementHelp.hidden = !replacing;
    authoring.resize.hidden = !replacing;
    authoring.altField.hidden = !inserting;
    clearPicturePreview();
}

function clearPicturePreview() {
    authoring.preview.hidden = true;
    delete authoring.preview.dataset.align;
    authoring.image.removeAttribute('src');
    authoring.pictureSize.textContent = '';
}

function readPictureData(file, signal) {
    const reader = new FileReader();
    const abort = () => reader.abort();
    signal.addEventListener('abort', abort);
    return new Promise((resolve, reject) => {
        reader.onload = () => resolve(reader.result.slice(reader.result.indexOf(',') + 1));
        reader.onerror = () => reject(new Error('The picture file could not be read.'));
        reader.onabort = () => reject(signal.reason);
        reader.readAsDataURL(file);
    }).finally(() => signal.removeEventListener('abort', abort));
}

function pictureDimensions(url, signal) {
    const image = new Image();
    let abort;
    return new Promise((resolve, reject) => {
        abort = () => {
            image.onload = image.onerror = null;
            image.removeAttribute('src');
            reject(signal.reason);
        };
        signal.addEventListener('abort', abort);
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
    }).finally(() => signal.removeEventListener('abort', abort));
}

function renderPicturePreview(pending) {
    const replacing = pending.kind === 'picture';
    const url = pending.image?.url ?? pending.picture?.dataUrl;
    if (!url) {
        clearPicturePreview();
        return;
    }
    if (authoring.image.getAttribute('src') !== url) authoring.image.src = url;
    authoring.preview.hidden = false;
    if (replacing) updatePictureSize();
    else authoring.pictureSize.textContent = `${pending.image.width} × ${pending.image.height} pt`;
}

async function previewPicture() {
    const pending = objectDraft;
    const inserting = pending.kind === 'upload';
    const [file] = authoring.file.files;
    pending.read?.abort();
    pending.fileSelected = Boolean(file);
    pending.image = null;
    const read = file ? new AbortController() : null;
    pending.read = read;
    const isCurrent = () => objectDraft === pending && pending.read === read;
    renderPicturePreview(pending);
    objects.error.textContent = '';
    updateObjectControls();
    if (!file) {
        if (inserting && !objects.dialog.open) closeObjectEdit();
        return;
    }
    if (inserting) objects.status.textContent = 'Loading picture…';
    try {
        if (file.size > pictureUploadLimit) throw new Error('Choose a picture under 1.4 MiB.');
        const data = await readPictureData(file, read.signal);
        if (!isCurrent()) return;
        const type = data.startsWith('iVBORw0KGg') ? 'png' : data.startsWith('/9j/') ? 'jpeg' : null;
        if (!type) throw new Error('Choose a PNG or JPEG picture.');
        const url = `data:image/${type};base64,${data}`;
        const dimensions = await pictureDimensions(url, read.signal);
        if (!isCurrent()) return;
        pending.image = { data, url, ...dimensions };
        renderPicturePreview(pending);
    } catch (error) {
        if (!isCurrent()) return;
        if (inserting && !objects.dialog.open) {
            objects.status.textContent = '';
            closeObjectEdit();
            showNotice(error.message);
        } else objects.error.textContent = error.message;
    } finally {
        if (isCurrent()) {
            pending.read = null;
            if (inserting) objects.status.textContent = '';
            updateObjectControls();
        }
    }
    if (inserting && pending.image && objectDraft === pending) await submitDirectAuthoring(pending);
}

function authoringChange(pending) {
    const { action } = pending;
    if (pending.kind === 'upload') {
        if (!pending.image) return null;
        if (authoring.alt.value.length > 256) {
            objects.error.textContent = 'Alternative text must be 256 characters or fewer.';
            authoring.alt.focus();
            return null;
        }
        const { data, width, height } = pending.image;
        return { pictureInsert: { data, width, height, alt: authoring.alt.value } };
    }
    const tableEdit = {};
    if (!authoring.grid.hidden) {
        if (!authoring.rows.reportValidity() || !authoring.columns.reportValidity()) return null;
        tableEdit.rows = authoring.rows.valueAsNumber;
        tableEdit.columns = authoring.columns.valueAsNumber;
    }
    if (pending.kind === 'insertTable' || action === 'insertNested') {
        if (tableEdit.rows * tableEdit.columns > 4000) {
            objects.error.textContent = 'Choose a table with 4,000 cells or fewer.';
            return null;
        }
        if (pending.kind === 'insertTable') return { tableEdit: { kind: 'insert', ...tableEdit } };
    }
    const { row, column, cell, table } = pending.target;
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
    if (!authoring.rowSetting.parentElement.hidden) tableEdit.enabled = authoring.rowSetting.checked;
    if (action === 'tableAlign' || action === 'cellVerticalAlign') tableEdit.align = authoring[action].value;
    if (action === 'cellMargins') {
        tableEdit.margins = {};
        for (const [side, input] of Object.entries(cellMargins)) {
            if (!input.reportValidity()) return null;
            if (tableFieldValue(input) !== pending.initialFields.get(input)) tableEdit.margins[side] = input.valueAsNumber;
        }
    }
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
            if (paragraph.canEditText !== true || paragraph.runs.some(run => run.link != null)) return null;
            return paragraph.canEditRuns === true && !paragraph.runs.every(validRun) ? null : paragraph;
        }
    }
    return null;
}

function sameObjectLayout(layout, source) {
    if (source == null || reviewsBySource.has(source)) return false;
    const saved = savedRevision.layout?.blocks[source];
    return layout === saved || JSON.stringify(layout) === JSON.stringify(saved);
}

// Source indexes may change when a body edit is saved. Keep editor keys in the
// draft, including for headings which do not have a saved source yet.
function referenceContext(key, action) {
    const keys = new Map(Array.from(sourceByKey, ([key, source]) => [source, key]));
    const targets = new Map();
    const headings = new Map();
    const levels = new Map();
    const groups = [];
    let reference, group;
    view.state.doc.forEach((block, _, index) => {
        const id = block.attrs.key;
        const source = sourceByKey.get(id);
        const item = !reviewsBySource.has(source) && savedRevision.layout?.blocks[source]?.reference;
        if (item?.kind === 'entry') {
            if (!group && index > 0) {
                const title = view.state.doc.child(index - 1);
                if (/^(?:table\s+of\s+)?contents$/i.test(headingText(title))) headings.delete(title.attrs.key);
            }
            group ??= [];
            if (!group.length) groups.push(group);
            const entry = { key: id, text: item.text, target: keys.get(item.target), page: item.page };
            group.push(entry);
            if (id === key) reference = entry;
            return;
        }
        group = null;
        if (id === key && item?.kind === action) reference = item;
        const heading = block.isTextblock && headingText(block);
        const text = heading || (item?.kind === 'heading' && item.text);
        if (text && text.length <= maxReferenceText && !/[\r\n\t]/.test(text)) {
            targets.set(id, text);
            if (heading) {
                headings.set(id, text);
                levels.set(id, headingLevel(block));
            }
        }
    });
    const entries = key == null ? groups[0] ?? [] : groups.find(rows => rows.some(row => row.key === key));
    // A heading can be cleared or changed to body text without losing its bookmark.
    // Refresh must still find the old list so it can remove those entries.
    if (action === 'contents' ? !entries || entries.some(row => row.target == null)
        : !reference || action === 'entry' && !targets.has(reference.target)) return;
    const snapshot = JSON.stringify(action === 'contents' || action === 'entry'
        ? [reference, entries, [...targets], [...levels]] : reference);
    return { reference, entries, targets, headings, levels, snapshot };
}

function browserHeadingPages(targets, existing = [], proposed) {
    const measured = contentsPageNumbers(view, savedRevision.layout?.page, targets, existing, proposed, headingLevel);
    if (measured) return measured;
    const pages = Array.from(controls.editor.querySelectorAll('.word-page-frame'), frame => frame.getBoundingClientRect());
    const result = new Map();
    let index = 0;
    view.state.doc.forEach((block, pos) => {
        if (index >= pages.length || !targets.has(block.attrs.key)) return;
        const bounds = view.nodeDOM(pos)?.getBoundingClientRect();
        if (!bounds?.height) return;
        while (index < pages.length && pages[index].bottom <= bounds.top) index++;
        if (pages[index]?.top <= bounds.top) result.set(block.attrs.key, index + 1);
    });
    return result;
}

function contentsLabel(label, heading) {
    // Preserve a manually typed section number and its exact spacing.
    const prefix = label?.match(/^\s*\d+(?:\.\d+)*[.)]?\s+/)?.[0] ?? '';
    return heading.startsWith(prefix) ? heading : prefix + heading;
}

function referenceValues() {
    const { action } = objectDraft;
    if (action === 'caption') return { prefix: captionEdit.prefix.value, text: captionEdit.text.value };
    const text = references.text.value;
    if (action === 'entry') return { target: Number(references.target.value), text, page: references.page.valueAsNumber };
    return { entries: Array.from(references.rows.children, row => {
        const [label, page] = row.querySelectorAll('input');
        return { target: Number(row.dataset.target), text: label.value, page: page.value ? page.valueAsNumber : undefined };
    }) };
}

function headingOptions(select, omit = new Set()) {
    select.replaceChildren();
    for (const [key, text] of objectDraft.targets) {
        if (!omit.has(key)) select.add(new Option(text, key));
    }
}

function contentsPage(target) {
    // The server retains an existing cache and starts new fields at page one.
    return objectDraft.entries.find(entry => entry.target === target)?.page ?? 1;
}

function renderContents(entries) {
    const { targets, insert } = objectDraft;
    const template = byId('word-contents-row').content.firstElementChild;
    const rows = entries.map(({ target, text, page }, index) => {
        const row = template.cloneNode(true);
        row.dataset.target = target;
        const [label, number] = row.querySelectorAll('input');
        label.value = text;
        number.value = page ?? '';
        number.placeholder = String(contentsPage(target));
        label.title = 'Links to ' + targets.get(target);
        label.setAttribute('aria-label', 'Entry ' + (index + 1));
        number.setAttribute('aria-label', 'Page for entry ' + (index + 1));
        for (const button of row.querySelectorAll('button')) {
            button.setAttribute('aria-label', button.title + ' · ' + (index + 1));
            button.disabled = button.dataset.move === 'up' && index === 0 ||
                button.dataset.move === 'down' && index === entries.length - 1;
        }
        return row;
    });
    references.rows.replaceChildren(...rows);
    headingOptions(references.heading, new Set(entries.map(entry => entry.target)));
    byId('word-contents-add').hidden = !references.heading.length;
    references.summary.textContent = !targets.size ? 'Apply a heading style such as Heading 1 to add an entry.'
        : !rows.length ? insert ? 'Choose a heading to get started.' : 'This will remove the table of contents.'
        : rows.length === 1 ? '1 linked entry' : rows.length + ' linked entries';
    if (targets.size > maxContentsRows && rows.length === maxContentsRows) {
        references.summary.textContent += '. Remove an entry to choose a different heading.';
    }
    references.append.disabled = rows.length >= maxContentsRows;
    references.refresh.disabled = !targets.size;
    references.pages.disabled = !rows.length;
}

function updatedContents(entries, pagesOnly = false, context = objectDraft, keepLabels = false) {
    const { targets, headings } = context;
    const previous = new Map(entries.map(row => [row.target, row]));
    const rows = pagesOnly ? entries : [...headings].slice(0, maxContentsRows).map(([target, heading]) => {
        const old = previous.get(target) ?? context.entries.find(row => row.target === target);
        const text = keepLabels && old ? old.text : contentsLabel(old?.text, heading);
        const row = { target, text, page: old?.page };
        // A full update follows promotions and demotions. Leave custom indents
        // and rows edited only for their labels or page numbers alone.
        if (keepLabels && old) {
            const paragraph = savedRevision.layout?.blocks[sourceByKey.get(old.key)]?.paragraph;
            const left = paragraph?.left ?? 0;
            if (/^(?:ContentsRow|CellBridgeContentsRow\d*)$/.test(paragraph?.styleId) &&
                left >= 0 && left <= 72 && left % 12 === 0 && left !== contentsIndent(context.levels.get(target)))
                row.refreshLevel = true;
        }
        return row;
    });
    const pages = browserHeadingPages(targets, context.entries, rows);
    return rows.map(row => ({ ...row, page: pages.get(row.target) ?? row.page }));
}

function openCaption(pending, event) {
    const { trigger, reference } = pending;
    const { editor, prefix, number, text, error } = captionEdit;
    // Resolve the click against the formatted preview before replacing its runs.
    let offset;
    if (event?.detail) {
        const { clientX: x, clientY: y } = event;
        const caret = document.caretPositionFromPoint?.(x, y) ?? document.caretRangeFromPoint?.(x, y);
        const node = caret?.offsetNode ?? caret?.startContainer;
        if (node && trigger.contains(node)) offset = previewTextOffset(trigger, node, caret.offset ?? caret.startOffset);
    }
    prefix.value = reference.prefix ?? '';
    number.textContent = reference.number;
    text.value = reference.text;
    error.textContent = '';
    pending.initial = referenceValues();
    pending.preview = [...trigger.childNodes];
    trigger.replaceChildren(editor);
    editor.hidden = false;
    updateReviewControls();
    const before = offset != null && offset <= prefix.value.length;
    const field = before ? prefix : text;
    field.focus({ preventScroll: true });
    if (offset != null) {
        const position = before ? offset : Math.max(0, offset - prefix.value.length - number.textContent.length);
        field.setSelectionRange(position, position);
    } else if (!event || event.type === 'keydown') field.select();
}

captionEdit.editor.addEventListener('input', event => {
    const pending = objectDraft;
    if (pending?.action !== 'caption' || pending.saving) return;
    if (pending.saveFailed || event.target.hasAttribute('aria-invalid') && validReferenceText(event.target.value)) {
        event.target.removeAttribute('aria-invalid');
        captionEdit.error.textContent = '';
        pending.saveFailed = false;
    }
    updateObjectControls();
});
captionEdit.editor.addEventListener('keydown', event => {
    if (event.isComposing) return;
    if (event.key === 'Tab') {
        const { prefix, text } = captionEdit;
        if (event.target !== (event.shiftKey ? text : prefix)) return;
        event.preventDefault();
        (event.shiftKey ? prefix : text).focus();
        return;
    }
    if (event.key !== 'Escape' && event.key !== 'Enter' &&
        !((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's')) return;
    event.preventDefault();
    if (objectDraft.saving) return;
    if (event.key === 'Escape' || !objectChanged()) closeObjectEdit();
    else void submitObjectEdit();
});
captionEdit.editor.addEventListener('focusout', event => {
    if (objectDraft?.action !== 'caption' || objectDraft.saving || objectDraft.saveFailed ||
        captionEdit.editor.contains(event.relatedTarget)) return;
    if (!objectChanged()) closeObjectEdit(undefined, { focus: false });
    else void submitObjectEdit({ blur: true });
});

function openReference(trigger, node, action = node?.attrs.layout.reference.kind ?? 'contents', event) {
    if (!canEdit || !objectEditsAvailable() || objectDraft || paragraphDialog.open || view.composing ||
        node && !view.dom.contains(trigger)) return;
    const key = node?.attrs.key;
    const context = referenceContext(key, action);
    if (!context) {
        showNotice('This reference has changed or its heading is unavailable. Reopen the document to check it.');
        return;
    }
    const { reference, entries } = context;
    const manager = action === 'contents';
    const insert = manager && !entries.length;
    objectDraft = { kind: 'reference', action, trigger, key, insert, ...context };
    if (action === 'caption') return openCaption(objectDraft, event);
    objects.pictureFields.hidden = authoring.tableFields.hidden = authoring.palette.hidden = authoring.uploadFields.hidden = true;
    objects.title.textContent = manager ? insert ? 'Insert table of contents' : 'Table of contents' : referenceTitles[action];
    objects.error.textContent = objects.status.textContent = '';
    objects.dialog.setAttribute('aria-describedby', 'word-reference-help');
    references.fields.hidden = false;
    references.manager.hidden = !manager;
    references.label.hidden = manager;
    references.entry.hidden = action !== 'entry';
    if (manager) {
        references.options.setAttribute('aria-expanded', 'true');
        const linked = entries.filter(row => context.targets.has(row.target));
        renderContents(insert ? updatedContents([]) : linked);
        references.help.textContent = insert
            ? 'Insert links at the start of the document. Page numbers are estimated at paper size.'
            : linked.length < entries.length
                ? 'Entries whose headings are now empty or body text will be removed when you apply.'
                : 'Refresh uses heading order. Update pages keeps your labels and order. Page numbers are estimated at paper size.';
    } else {
        references.text.value = reference.text;
        headingOptions(references.target);
        references.target.value = reference.target;
        references.page.value = reference.page;
        references.help.textContent = 'Changing the link keeps your label and page until you update them.';
    }
    objectDraft.initial = referenceValues();
    updateReviewControls();
    updateObjectControls();
    openObjectPanel(trigger, node ? 'right' : 'bottom');
    (manager ? references.rows.querySelector('input') ?? objects.cancel : references.text).focus();
}

async function updateContentsFromHeadings() {
    if (references.button.disabled || !canEdit || reviewNavigationBusy() || view.composing || paragraphDialog.open) return;
    reviewing = true;
    updateReviewControls();
    try {
        await flushObjectChanges();
        const context = referenceContext(undefined, 'contents');
        if (!context || dirty() || !objectEditsAvailable()) {
            showNotice('The headings or contents links changed. Check the document before updating the contents.');
            return;
        }
        if (!context.headings.size) {
            showNotice('Apply a heading style to the text you want in the table of contents.');
            return;
        }
        if (context.headings.size > maxContentsRows) {
            showNotice('Use Table of contents options to choose up to 256 headings.');
            return;
        }
        const entries = updatedContents(context.entries, false, context, true);
        const insert = !context.entries.length;
        if (entries.length === context.entries.length && entries.every((row, i) => {
            const old = context.entries[i];
            return !row.refreshLevel && old.target === row.target && old.page === row.page && old.text === row.text;
        })) {
            objects.status.textContent = 'Table of contents is up to date.';
            return;
        }
        const referenceEdit = referenceCommand({ ...context, action: 'contents', insert }, { entries });
        const data = await post(session, { referenceEdit });
        recordServerChange(data);
        installServerRevision(data);
        clearTableCell();
        if (insert) view.dom.querySelector('.word-contents-link')?.scrollIntoView?.({ block: 'center' });
        objects.status.textContent = insert ? 'Table of contents inserted.' : 'Table of contents updated.';
    } catch (error) {
        if (error.status === 409) {
            saveFailure = { conflict: true };
            clearServerHistory();
        }
        showNotice(session.recoveryMessage ? '' : error.message, { copy: dirty() });
    } finally {
        reviewing = false;
        updateReviewControls();
    }
}

references.options.addEventListener('click', () => openReference(references.options));
references.button.addEventListener('click', () => updateContentsFromHeadings());
references.manage.addEventListener('click', () => {
    if (objectDraft?.action !== 'entry' || objectChanged() || objectDraft.saving) return;
    const { trigger, key } = objectDraft;
    const node = reviewBlock(key)?.block;
    if (!node) return;
    closeObjectEdit(key, { focus: false });
    openReference(trigger, node, 'contents');
});
references.sync.addEventListener('click', () => {
    const key = Number(references.target.value);
    const { targets } = objectDraft;
    references.text.value = contentsLabel(references.text.value, targets.get(key));
    const page = browserHeadingPages(targets).get(key);
    if (page) references.page.value = page;
    objects.error.textContent = '';
    updateObjectControls();
});
references.manager.addEventListener('click', event => {
    const button = event.target.closest('button');
    if (!button || button.matches(':disabled') || objectDraft?.action !== 'contents') return;
    const { entries } = referenceValues();
    const move = button.dataset.move;
    let index;
    if (move) {
        index = Array.from(references.rows.children).indexOf(button.closest('li'));
        const [row] = entries.splice(index, 1);
        if (move !== 'remove') {
            index += move === 'up' ? -1 : 1;
            entries.splice(index, 0, row);
        }
        renderContents(entries);
    } else if (button === references.append) {
        const target = Number(references.heading.value);
        index = entries.length;
        const old = objectDraft.entries.find(row => row.target === target);
        entries.push({ target, text: old?.text ?? objectDraft.targets.get(target),
            page: old?.page ?? browserHeadingPages(objectDraft.targets).get(target) });
        renderContents(entries);
    } else {
        const pagesOnly = button === references.pages;
        const updated = updatedContents(entries, pagesOnly);
        const unchanged = JSON.stringify(updated) === JSON.stringify(entries);
        renderContents(updated);
        references.summary.textContent += unchanged ? '. No changes found.'
            : pagesOnly ? '. Page numbers updated.' : '. Refreshed from headings.';
        if (button === references.refresh && !button.matches(':focus')) button.focus();
    }
    objects.error.textContent = '';
    updateObjectControls();
    if (index == null) return;
    const row = references.rows.children[Math.min(index, entries.length - 1)];
    const next = row?.querySelector(`[data-move="${move}"]:enabled`) ?? row?.querySelector('input') ?? references.heading;
    next.focus();
});

function pageSetupAvailable() {
    return savedRevision.canEditPageSetup === true && savedRevision.canWrite !== false &&
        pageFields.every(field => Number.isFinite(savedRevision.layout?.page?.[field]));
}

function updatePageFields(target) {
    const { size, orientation, margins } = pageSetup;
    const landscape = orientation.value === 'landscape';
    const { width, height } = pageInputs;
    if (target === size && paperSizes[size.value]) {
        const [short, long] = paperSizes[size.value];
        width.value = landscape ? long : short;
        height.value = landscape ? short : long;
    } else if (target === orientation && landscape !== (width.valueAsNumber > height.valueAsNumber)) {
        [width.value, height.value] = [height.value, width.value];
    } else if (target === margins && marginPresets[margins.value]) {
        for (const [field, value] of Object.entries(marginPresets[margins.value])) pageInputs[field].value = value;
    }

    const page = objectValues('pageSetup');
    const rotated = page.width > page.height;
    orientation.value = rotated ? 'landscape' : 'portrait';
    orientation.disabled = !width.validity.valid || !height.validity.valid || page.width === page.height;
    size.value = Object.keys(paperSizes).find(key => {
        const [short, long] = paperSizes[key];
        return page.width === (rotated ? long : short) && page.height === (rotated ? short : long);
    }) ?? 'custom';
    margins.value = Object.keys(marginPresets).find(key =>
        Object.entries(marginPresets[key]).every(([field, value]) => page[field] === value)) ?? 'custom';
    for (const field of ['top', 'bottom', 'left', 'right', ...Object.keys(pageDistances)]) {
        const axis = field === 'left' || field === 'right' ? page.width : page.height;
        (pageInputs[field] ?? pageDistances[field]).max = Number.isFinite(axis) ? String(axis * .4) : '';
    }
    const help = byId('word-page-first-help');
    help.hidden = !page.differentFirstPage;
    const { firstHeader, firstFooter } = savedRevision.layout.page;
    help.textContent = firstHeader?.length || firstFooter?.length
        ? 'These fields edit the default header and footer. Shared content also changes on page 1.'
        : 'Page 1 has no header or footer. Text and page numbers below start on page 2.';
}

function validateStoryText(input, value) {
    if (value.length <= input.maxLength && !/[\p{Cc}\p{Cs}\u2028\u2029\ufffe\uffff]/u.test(value)) return true;
    objects.error.textContent = 'Use a single line of up to 512 characters.';
    if (objectDraft.story) showNotice(objects.error.textContent);
    input.focus();
    return false;
}

function validatePageSetup(page) {
    const story = objectDraft.story;
    if (story) return validateStoryText(story.input, page[story.field]);
    for (const [field, input] of Object.entries({ ...pageInputs, ...pageDistances })) {
        if (input.disabled || field in pageDistances && page[field] === objectDraft.initial[field]) continue;
        const dimension = field === 'width' || field === 'height';
        const axis = field === 'left' || field === 'right' ? page.width : page.height;
        // Check the limit again at Word's twentieth-of-a-point precision.
        if (input.validity.valid && (dimension || Math.round(page[field] * 20) <= Math.round(axis * 20) * .4)) continue;
        objects.error.textContent = dimension ? 'Enter a width and height from 144 to 1584 pt.'
            : field in pageDistances ? 'Enter a distance between 0 and 40% of the page height.'
            : 'Each margin must be between 0 and 40% of the corresponding page dimension.';
        input.focus();
        return false;
    }
    for (const [field, input] of Object.entries(pageStories)) {
        if (page[field] !== undefined && !validateStoryText(input, page[field])) return false;
    }
    return true;
}

function openPageSetup(anchor = pageSetup.button, story) {
    if (!canEdit || writeBlocked() || objectDraft || paragraphDialog.open || view.composing || !pageSetupAvailable()) return;
    const page = savedRevision.layout.page;
    for (const field of pageFields) pageInputs[field].value = page[field];
    for (const [field, input] of Object.entries(pageOptions)) {
        input.disabled = input.parentElement.hidden = page[field] == null;
        if (input.type === 'checkbox') input.checked = page[field] === true;
        else input.value = page[field] ?? '';
    }
    pageSetup.fields.toggleAttribute('data-stories-only', Boolean(story));
    updatePageFields();
    objectDraft = { kind: 'pageSetup', trigger: pageSetup.button, initial: objectValues('pageSetup') };
    objects.pictureFields.hidden = authoring.tableFields.hidden = authoring.palette.hidden = authoring.uploadFields.hidden = true;
    objects.title.textContent = story ? 'Header and footer' : 'Page setup';
    objects.error.textContent = objects.status.textContent = '';
    pageSetup.fields.hidden = false;
    pageSetup.button.setAttribute('aria-expanded', 'true');
    updateReviewControls();
    updateObjectControls();
    openObjectPanel(anchor);
    (story ?? pageSetup.size).focus();
}

pageSetup.button.addEventListener('click', () => openPageSetup());

function pageStoryTarget(page, kind, first) {
    const prefix = kind === 'header' ? 'firstHeader' : 'firstFooter';
    const separate = page.differentFirstPage && page[prefix + 'Shared'] !== true;
    const field = (separate && first ? prefix : kind) + 'Text';
    if (typeof page[field] !== 'string') return null;
    return { field, scope: !separate ? 'All pages' : first ? 'First page' : 'From page 2' };
}

function placePageStoryInput(story, region) {
    // Number fields are separate spans managed by pagination. Replace only the label.
    story.label = region.querySelector('p > span:first-child');
    if (story.label) story.label.replaceWith(story.input);
    else region.append(story.input);
}

controls.editor.addEventListener('word-pagination', () => {
    const story = objectDraft?.story;
    if (!story || story.input.isConnected) return;
    const regions = controls.editor.querySelectorAll('.word-page-frame > .word-' + story.kind);
    const index = Math.min(story.index, regions.length - 1);
    const target = pageSetupAvailable() && pageStoryTarget(savedRevision.layout.page, story.kind, index === 0);
    if (regions[index] && target?.field === story.field) placePageStoryInput(story, regions[index]);
    else {
        // A reflow can remove every page using this story. Keep its draft off the unrelated first page.
        story.label = null;
        pageSetup.storyStatus.append(story.input);
    }
    if (!objectDraft.saving && document.activeElement === document.body) story.input.focus({ preventScroll: true });
});

controls.editor.addEventListener('dblclick', event => {
    const region = event.target.closest('.word-page-frame > :is(.word-header, .word-footer)');
    if (!region || pageSetup.button.disabled || !canEdit || !objectEditsAvailable() || !pageSetupAvailable() ||
        objectDraft || paragraphDialog.open || view.composing) return;
    const kind = region.classList.contains('word-header') ? 'header' : 'footer';
    const page = savedRevision.layout.page;
    const frame = region.parentElement;
    const index = [...frame.parentElement.children].indexOf(frame);
    const target = pageStoryTarget(page, kind, index === 0);
    if (!target) return;
    event.preventDefault();
    const input = document.createElement('input');
    input.id = 'word-story-text';
    input.type = 'text';
    input.autocomplete = 'off';
    input.maxLength = pageStories[kind + 'Text'].maxLength;
    input.value = page[target.field];
    const name = pageOptionLabels[kind + 'Text'] + ' · ' + target.scope;
    input.setAttribute('aria-label', name);
    pageSetup.storyStatus.textContent = name + ' · Enter saves · Esc cancels';
    const story = { ...target, input, kind, index };
    const initial = Object.fromEntries([...pageFields, ...Object.keys(pageOptions), target.field]
        .filter(field => page[field] != null).map(field => [field, page[field]]));
    const pending = objectDraft = { kind: 'pageSetup', story, initial, trigger: view.dom };
    objects.error.textContent = '';
    placePageStoryInput(story, region);
    function finish(cancel = false) {
        if (objectDraft !== pending || pending.saving) return;
        if (cancel || !objectChanged()) closeObjectEdit(undefined, { focus: document.activeElement === input });
        else void submitObjectEdit();
    }
    input.addEventListener('input', () => {
        pending.saveFailed = false;
        if (!saveFailure && objects.error.textContent && controls.noticeText.textContent === objects.error.textContent) showNotice();
        updateObjectControls();
    });
    input.addEventListener('keydown', key => {
        if (key.isComposing || !(key.key === 'Escape' || key.key === 'Enter' ||
            (key.ctrlKey || key.metaKey) && key.key.toLowerCase() === 's')) return;
        key.preventDefault();
        finish(key.key === 'Escape');
    });
    input.addEventListener('blur', () => {
        if (input.isConnected && !pending.saveFailed) finish();
    });
    updateReviewControls();
    updateObjectControls();
    input.focus({ preventScroll: true });
    input.select();
});

function cellWritable(pending) {
    return pending === objectDraft && !pending.saving && !pending.stale && objectEditsAvailable();
}

function focusCellEditor() {
    const rich = objectDraft?.rich;
    if (rich?.editable) rich.focus();
    else (rich?.dom ?? cellEdit.input).focus({ preventScroll: true });
}

function toggleCellMark(name) {
    const { rich } = objectDraft;
    if (!cellWritable(objectDraft) || rich.composing) return;
    toggleMark(schema.marks[name], null, { removeWhenPresent: false })(rich.state, tr => rich.dispatch(closeHistory(tr)));
}

function applyCellText() {
    if (objectDraft.saving) return;
    if (objectChanged()) void submitObjectEdit();
    else closeObjectEdit();
}

function mountRichCell(pending, paragraph, direction) {
    // This paragraph's source run numbers are local to the cell, independent
    // of the body's source mapping, which can change during a save.
    pending.paragraph = paragraph;
    pending.sources = new Map();
    const content = runContent(paragraph.runs, pending.key, pending.sources);
    const block = schema.nodes.paragraph.create({ key: pending.key }, content);
    const doc = schema.nodes.doc.create(null, block);
    pending.initial = doc;
    const selection = direction === 'up' ? Selection.atEnd(doc) : direction === 'down' ? Selection.atStart(doc)
        : TextSelection.create(doc, 1, block.content.size + 1);
    const writable = () => cellWritable(pending);
    cellEdit.input.hidden = true;
    cellEdit.input.removeAttribute('aria-label');
    pending.rich = new EditorView(dom => cellEdit.input.after(dom), {
        state: EditorState.create({ doc, selection, plugins: [history()] }),
        editable: writable,
        attributes: () => ({
            id: 'word-cell-rich', role: 'textbox', tabindex: '0', 'aria-label': cellLabel,
            'aria-multiline': 'true', 'aria-readonly': String(!writable()),
            'aria-describedby': 'word-cell-edit-help word-cell-rich-help', 'aria-keyshortcuts': 'Alt+F10',
        }),
        ...editorScrollInsets(),
        nodeViews: {
            paragraph() {
                const dom = document.createElement(pending.trigger.localName);
                dom.style.cssText = pending.trigger.style.cssText;
                return { dom, contentDOM: dom };
            },
        },
        handleDOMEvents: {
            drop(_, event) { event.preventDefault(); return true; },
            paste(editor, event) {
                event.preventDefault();
                // Use destination marks only. Never import links, HTML or run IDs.
                const text = event.clipboardData?.getData('text/plain').replace(/\r\n?/g, '\n');
                if (!text || !writable()) return true;
                if (/[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u.test(text)) {
                    cellEdit.error.textContent = 'The clipboard contains characters Word cannot save.';
                    return true;
                }
                editor.dispatch(closeHistory(editor.state.tr.insertText(text)).scrollIntoView());
                return true;
            },
            beforeinput(editor, event) {
                if (event.isComposing || editor.composing || !event.cancelable) return false;
                const type = event.inputType;
                const mark = { formatBold: 'bold', formatItalic: 'italic', formatUnderline: 'underline',
                    formatStrikeThrough: 'strike' }[type];
                if (type !== 'insertParagraph' && type !== 'insertLineBreak' && type !== 'historyUndo' &&
                    type !== 'historyRedo' && !type.startsWith('format') && !type.startsWith('insertFromPaste') &&
                    type !== 'insertFromDrop') return false;
                event.preventDefault();
                if (!writable()) return true;
                if (type === 'insertParagraph') applyCellText();
                else if (type === 'insertLineBreak') editor.dispatch(editor.state.tr.insertText('\n').scrollIntoView());
                else if (type === 'historyUndo' || type === 'historyRedo') applyHistory(type === 'historyUndo');
                else if (mark) toggleCellMark(mark);
                return true;
            },
        },
        dispatchTransaction(tr) {
            if (objectDraft !== pending) return;
            if (tr.docChanged) {
                const tooLong = tr.doc.firstChild.content.size > cellEdit.input.maxLength;
                if (!writable() || tooLong || tr.doc.childCount !== 1 || !tr.doc.firstChild.isTextblock) {
                    if (tooLong) cellEdit.error.textContent = 'Use no more than 32,768 characters in a table paragraph.';
                    // Restore any DOM changes from native typing or composition.
                    this.updateState(this.state);
                    return;
                }
                cellEdit.error.textContent = '';
            }
            this.updateState(this.state.apply(tr));
            if (tr.docChanged) updateObjectControls();
            else updateMarkButtons(this.state, writable());
        },
    });
}

function objectValues(kind) {
    if (kind === 'style') return styleValues();
    if (kind === 'reference') return referenceValues();
    if (kind === 'pageSetup') {
        const story = objectDraft?.story;
        if (story) return { ...objectDraft.initial, [story.field]: story.input.value };
        const page = Object.fromEntries(pageFields.map(field => [field, pageInputs[field].valueAsNumber]));
        for (const [field, input] of Object.entries(pageOptions)) {
            if (!input.disabled) page[field] = input.type === 'number' ? input.valueAsNumber
                : input.type === 'checkbox' ? input.checked : input.value;
        }
        return page;
    }
    if (kind === 'text') {
        const { rich, paragraph, sources } = objectDraft;
        return rich ? { runs: serializeRuns(rich.state.doc.firstChild, paragraph, sources) } : { text: cellEdit.input.value };
    }
    return pictureValues(objectDraft.picture);
}

function pictureValues(picture) {
    const number = input => input.value === '' ? '' : String(input.valueAsNumber);
    const values = { width: number(objects.width), height: number(objects.height), alt: objects.alt.value };
    if (picture.canEditName === true) values.name = objects.name.value;
    if (picture.canEditAlignment === true) values.alignment = objects.alignment.value;
    return values;
}

function objectChanged() {
    if (objectDraft.kind === 'style') return Object.keys(styleChanges(objectDraft.initial, styleValues())).length > 0;
    if (objectDraft.kind === 'reference') return JSON.stringify(referenceValues()) !== JSON.stringify(objectDraft.initial);
    if (objectDraft.rich) return !objectDraft.rich.state.doc.eq(objectDraft.initial);
    if (objectDraft.authoring) {
        if (objectDraft.kind === 'upload') return Boolean(objectDraft.fileSelected || authoring.alt.value);
        if (objectDraft.kind === 'layout')
            return tableProperties.has(objectDraft.action) ? tableFieldsChanged(objectDraft) : Boolean(objectDraft.action);
        return authoring.rows.value !== '3' || authoring.columns.value !== '3';
    }
    const values = objectValues(objectDraft.kind);
    return Boolean(objectDraft.fileSelected) ||
        Object.entries(objectDraft.initial).some(([field, initial]) => values[field] !== initial);
}

function objectDraftHasEdits() {
    return objectDraft.kind === 'layout' ? tableFieldsChanged(objectDraft) : objectChanged();
}

function updateObjectRecovery() {
    const pending = objectDraft;
    if (!pending || pending.kind !== 'text' && !pending.story && pending.action !== 'caption' && !objects.dialog.open) return;
    const hasEdits = pending.kind === 'insertTable' || pending.insert || objectChanged();
    const needed = hasEdits && Boolean(pending.saveFailed || session.saveBlock);
    if (!needed && !pending.recoveryVisible) return;
    pending.recoveryVisible = needed;
    const inPanel = pending.kind !== 'text' && pending.action !== 'caption';
    session.setRecoveryNeeded(needed || Boolean(saveFailure && dirty()), needed && inPanel ? objects.dialog : undefined);
}

function canRemovePicture(pending) {
    return pending.kind === 'picture' && pending.tableParagraph == null && pending.picture.canDelete === true;
}

function updateObjectControls() {
    const { saving, stale, kind, fileSelected, image, read, action, unavailableActions } = objectDraft;
    const changed = objectChanged();
    updateObjectRecovery();
    if (action === 'caption') {
        const blocked = Boolean(saving || stale || !objectEditsAvailable());
        for (const input of [captionEdit.prefix, captionEdit.text]) {
            input.readOnly = blocked;
            if (!window.CSS?.supports('field-sizing', 'content')) input.size = Math.max(1, input.value.length);
        }
        updateSaveStatus();
        return;
    }
    if (kind === 'text') {
        const writable = cellWritable(objectDraft);
        cellEdit.input.readOnly = !writable;
        const { rich } = objectDraft;
        if (rich) {
            if (rich.editable !== writable) rich.updateState(rich.state);
            updateMarkButtons(rich.state, rich.editable);
            updateHistoryButtons();
        }
        cellEdit.apply.disabled = !writable || !changed;
        cellEdit.cancel.disabled = Boolean(saving);
        cellEdit.layout.hidden = selectedTableCell?.cell !== objectDraft.cell;
        cellEdit.layout.disabled = !writable;
        cellEdit.progress.textContent = saving ? 'Saving table text…' : '';
        updateSaveStatus();
        return;
    }
    const ready = kind === 'upload' ? Boolean(image)
        : kind === 'layout' ? changed
            : kind === 'insertTable' || changed && (!fileSelected || Boolean(image));
    objects.cancel.textContent = changed ? 'Discard changes' : 'Cancel';
    objects.cancel.disabled = saving;
    const blocked = Boolean(saving || stale || writeBlocked());
    if (kind === 'pageSetup') {
        if (objectDraft.story) objectDraft.story.input.readOnly = blocked || !objectEditsAvailable();
        else pageSetup.fields.disabled = blocked;
    }
    if (kind === 'style') styleFields.disabled = blocked;
    if (changed && objectDraft.confirmRemove) objectDraft.confirmRemove = false;
    const confirming = Boolean(objectDraft.confirmRemove);
    objects.remove.hidden = confirming || !canRemovePicture(objectDraft);
    objects.remove.disabled = blocked || changed;
    objects.question.hidden = objects.confirmRemove.hidden = !confirming;
    objects.confirmRemove.disabled = blocked || !confirming;
    objects.apply.disabled = blocked || !ready || confirming;
    objects.apply.hidden = confirming || kind === 'layout' && !action;
    objects.apply.textContent = kind === 'upload' || kind === 'insertTable' || kind === 'layout' && action === 'insertNested'
        ? 'Insert' : kind === 'layout' && action.startsWith('delete') ? 'Delete' : 'Apply';
    if (kind === 'style') objects.apply.textContent = 'Update style';
    if (kind === 'reference') {
        references.fields.disabled = blocked;
        references.manage.disabled = changed;
        if (action === 'contents') {
            const empty = !references.rows.childElementCount;
            if (objectDraft.insert) {
                objects.apply.textContent = 'Insert';
                objects.apply.disabled = blocked || empty;
            } else if (empty) objects.apply.textContent = 'Remove table';
        }
    }
    if (kind === 'layout') {
        authoring.back.disabled = blocked;
        for (const [command, button] of tableActions) {
            button.disabled = blocked || Boolean(unavailableActions[command]);
            button.title = unavailableActions[command] || '';
        }
        for (const input of [authoring.rowSetting, authoring.tableAlign, authoring.cellVerticalAlign, ...Object.values(cellMargins)])
            input.disabled = blocked;
    }
    for (const input of [authoring.file, authoring.rows, authoring.columns, authoring.size,
        authoring.color, authoring.alt]) input.disabled = Boolean(saving);
    for (const input of [objects.width, objects.height, objects.alt]) input.readOnly = blocked;
    objects.lock.disabled = authoring.resize.disabled = blocked;
    if (kind === 'picture') {
        authoring.file.disabled = blocked;
        objects.name.disabled = blocked || objectDraft.picture.canEditName !== true;
        objects.alignment.disabled = blocked || objectDraft.picture.canEditAlignment !== true;
        authoring.preview.dataset.align = objects.alignment.value;
    }
    authoring.resetPicture.hidden = kind !== 'picture' || !fileSelected;
    authoring.resetPicture.disabled = blocked;
    authoring.resetPicture.textContent = read ? 'Cancel loading picture' : 'Use original picture';
    objects.progress.textContent = saving ? 'Saving changes…' : read ? 'Loading picture…' : '';
    updateSaveStatus();
}

function openObjectEdit(node, target, { direction, size, coords } = {}) {
    if (!canEdit || !objectEditsAvailable() || objectDraft || paragraphDialog.open || view.composing) return;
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
    const pending = { key, layout, kind, tableParagraph, trigger: target, anchorIndex: view.state.doc.children.indexOf(node) };
    objects.status.textContent = '';
    if (kind === 'text') {
        pending.cell = target.closest('td, th');
        const cell = authoringCell(target);
        if (cell) selectTableCell(node, cell);
        else clearTableCell();
        pending.cell.classList.add('word-cell-editing');
        cellEdit.error.textContent = '';
        objectDraft = pending;
        if (object.canEditRuns === true) mountRichCell(pending, object, direction);
        else {
            cellEdit.input.value = paragraphText(object);
            pending.initial = objectValues(kind);
            pending.originalHeight = target.getBoundingClientRect().height / tableZoom(target);
            styleCellEditor(cellEdit.input, target);
        }
        // Keep the original text's intrinsic width in the table's column sizing.
        target.setAttribute('data-word-inline-hidden', '');
        target.after(cellEdit.form);
        cellEdit.form.hidden = false;
        // The fixed action bar must also clear the pagination offsets on merged cells.
        if (typeof cellEdit.actions.showPopover === 'function') {
            cellEdit.actions.setAttribute('popover', 'manual');
            cellEdit.actions.showPopover();
        }
        if (!pending.rich) {
            pending.originalWidth = cellEdit.input.clientWidth;
            resizeCellEditor(pending);
        }
        updateReviewControls();
        updateCellActionHeight();
        positionCellActions();
        const { rich } = pending;
        if (rich && coords && document.elementFromPoint) {
            const hit = rich.posAtCoords(coords);
            if (hit) rich.dispatch(rich.state.tr.setSelection(Selection.near(rich.state.doc.resolve(hit.pos))));
        }
        focusCellEditor();
        if (!rich) {
            if (direction) {
                const offset = direction === 'up' ? cellEdit.input.value.length : 0;
                cellEdit.input.setSelectionRange(offset, offset);
            } else cellEdit.input.select();
        }
        (rich?.dom ?? cellEdit.input).scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
        return;
    }
    authoring.tableFields.hidden = true;
    showPicturePicker(kind);
    objects.title.textContent = 'Picture properties';
    objects.pictureFields.hidden = false;
    objects.name.parentElement.hidden = object.canEditName !== true;
    objects.name.value = object.name ?? '';
    objects.alignment.parentElement.hidden = object.canEditAlignment !== true;
    objects.alignment.value = object.alignment ?? object.align ?? 'left';
    objects.width.disabled = objects.height.disabled = false;
    objects.width.value = formatDimension(object.width);
    objects.height.value = formatDimension(object.height);
    objects.lock.checked = true;
    objects.alt.value = object.alt ?? '';
    objects.error.textContent = '';
    objectDraft = {
        ...pending, picture: object, initial: pictureValues(object),
        ratio: object.width / object.height, dimension: objects.width,
    };
    renderPicturePreview(objectDraft);
    if (size) {
        resizePicture(size);
        if (objectChanged()) void submitObjectEdit();
        else closeObjectEdit();
        return;
    }
    updateReviewControls();
    updateObjectControls();
    openObjectPanel(target, 'right');
    const first = object.canEditName === true ? objects.name : objects.width;
    first.focus();
    first.select();
}

function openObjectPanel(anchor, side = 'bottom') {
    window.CellBridgePanel.open(objects.dialog, anchor, {
        side, keepOpen: () => Boolean(objectDraft && (objectDraft.saving || objectDraftHasEdits())),
    });
    objects.dialog.scrollTop = 0;
    updateObjectRecovery();
}

function closeObjectEdit(key = objectDraft.key, { focus = true, destination } = {}) {
    const story = objectDraft.story;
    const { kind, action, preview, tableParagraph, trigger, read, cell, rich, recoveryVisible, authoring: authored } = objectDraft;
    objectDraft = null;
    if (kind === 'upload' || kind === 'picture') {
        read?.abort();
        authoring.file.value = '';
        clearPicturePreview();
    }
    if (action === 'caption') {
        captionEdit.editor.hidden = true;
        for (const input of [captionEdit.prefix, captionEdit.text]) {
            input.removeAttribute('aria-invalid');
            input.value = '';
        }
        objects.dialog.before(captionEdit.editor);
        trigger.replaceChildren(...preview);
    } else if (kind === 'text') {
        rich?.destroy();
        cellEdit.input.hidden = false;
        cellEdit.input.setAttribute('aria-label', cellLabel);
        cellEdit.actions.hidePopover?.();
        cellEdit.form.hidden = true;
        cellEdit.form.removeAttribute('style');
        cellEdit.input.removeAttribute('style');
        cell.classList.remove('word-cell-editing');
        trigger.removeAttribute('data-word-inline-hidden');
        objects.dialog.before(cellEdit.form);
        cellEdit.input.value = '';
    } else {
        if (objects.dialog.open) objects.dialog.close();
        if (kind === 'style') {
            styleFields.hidden = styleFields.disabled = true;
            editStyle.setAttribute('aria-expanded', 'false');
            objects.dialog.removeAttribute('aria-describedby');
        }
        if (kind === 'reference') {
            references.fields.hidden = references.fields.disabled = true;
            references.rows.replaceChildren();
            references.options.setAttribute('aria-expanded', 'false');
            objects.dialog.removeAttribute('aria-describedby');
        }
        if (kind === 'pageSetup') {
            if (story) {
                if (story.label) story.input.replaceWith(story.label);
                else story.input.remove();
                pageSetup.storyStatus.textContent = '';
                if (!saveFailure && objects.error.textContent && controls.noticeText.textContent === objects.error.textContent) showNotice();
            }
            pageSetup.fields.hidden = pageSetup.fields.disabled = true;
            pageSetup.button.setAttribute('aria-expanded', 'false');
        }
        if (kind === 'layout') {
            objects.dialog.classList.remove('word-layout-dialog');
            objects.dialog.removeAttribute('aria-describedby');
        }
    }
    if (recoveryVisible) session.setRecoveryNeeded(Boolean(saveFailure && dirty()));
    if (session.recoveryMessage && !dirty() && !uncertainDocument) controls.copy.hidden = true;
    updateReviewControls();
    if (!focus) return;
    if (authored || kind === 'style' || kind === 'pageSetup' || kind === 'reference' && trigger === references.options) {
        const focus = trigger?.isConnected && !trigger.disabled ? trigger : view.dom;
        focus.focus({ preventScroll: true });
        return;
    }
    const block = reviewBlock(key);
    const dom = block && view.nodeDOM(block.pos);
    const getTarget = ordinal => dom?.querySelector(`[data-object-edit="${kind}"]${ordinal == null
        ? ':not([data-table-paragraph])' : `[data-table-paragraph="${ordinal}"]`}:not([inert] *)`);
    if (destination?.direction && destination.tableParagraph == null && dom) {
        focusPastTable(block.block, block.pos, dom, destination.direction);
        return;
    }
    const next = destination?.tableParagraph == null ? null : getTarget(destination.tableParagraph);
    const target = kind === 'reference' ? dom?.querySelector('.word-edit-reference') : next ?? getTarget(tableParagraph);
    (target ?? (dom?.tabIndex >= 0 ? dom : view.dom)).focus({ preventScroll: true });
    if (next) openObjectEdit(block.block, next, destination);
}

function formatDimension(value) {
    return String(Number(value.toFixed(2)));
}

function pictureDimension(input, field) {
    const { initial, picture } = objectDraft;
    return input.valueAsNumber === Number(initial[field]) ? picture[field] : input.valueAsNumber;
}

function bindPictureResize(node, dom) {
    let drag;
    for (const image of dom.querySelectorAll('img[data-object-edit="picture"]')) {
        const frame = element('span', '', 'word-picture-frame');
        const handle = element('span', '', 'word-picture-handle');
        handle.title = 'Drag to resize picture';
        handle.setAttribute('aria-hidden', 'true');
        image.replaceWith(frame);
        frame.append(image, handle);
        handle.addEventListener('click', event => event.stopPropagation());
        handle.addEventListener('pointerdown', event => {
            if (event.button !== 0 || event.isPrimary === false) return;
            drag?.abort();
            drag = new AbortController();
            startPictureResize(event, node, image, drag);
        });
    }
    return () => drag?.abort();
}

function startPictureResize(event, node, image, listeners) {
    const handle = event.currentTarget;
    const pending = objectDraft;
    const { key, layout } = node.attrs;
    const available = () => canEdit && objectEditsAvailable() && !formatPainter && !view.composing && !paragraphDialog.open &&
        !linkDialog.open && !commentDraft && !peerRefreshPending && view.dom.contains(image) && !image.closest('[inert]') &&
        objectDraft === pending && (!pending || pending.trigger === image && !pending.stale && !pending.drag) &&
        sameObjectLayout(layout, sourceByKey.get(key));
    const selection = document.getSelection();
    if (!available() || (selection && !selection.isCollapsed && selection.containsNode(image, true))) return;
    const picture = objectProjection(layout, 'picture', image.hasAttribute('data-table-paragraph')
        ? Number(image.dataset.tableParagraph) : undefined);
    const rect = image.getBoundingClientRect();
    if (!picture || !(rect.width > 0 && rect.height > 0 && picture.width > 0 && picture.height > 0)) return;
    const { width, height } = picture;
    const ratio = !pending || objects.lock.checked ? width / height : null;
    // Measure the rendered scale, including document zoom and max-width inside a narrow cell.
    const drag = { x: event.clientX, y: event.clientY, width, height, scale: rect.width / width };
    const zoom = tableZoom(image);
    const guide = element('div', '', 'word-picture-guide');
    const preview = document.createElement('img');
    preview.src = pending?.image?.url ?? image.src;
    const label = element('span', '');
    guide.setAttribute('aria-hidden', 'true');
    guide.append(preview, label);
    const options = { signal: listeners.signal, capture: true };
    event.preventDefault();
    handle.setPointerCapture(event.pointerId);
    const stop = () => listeners.abort();
    listeners.signal.addEventListener('abort', () => {
        guide.remove();
        if (handle.hasPointerCapture?.(event.pointerId)) handle.releasePointerCapture(event.pointerId);
    }, { once: true });
    window.addEventListener('blur', stop, { signal: listeners.signal });
    document.addEventListener('keydown', key => {
        if (key.key !== 'Escape') return;
        key.preventDefault();
        key.stopPropagation();
        stop();
    }, options);
    const move = pointer => {
        if (event.pointerId !== pointer.pointerId) return;
        if (pointer.type !== 'pointermove') stop();
        if (pointer.type === 'pointercancel' || pointer.type === 'lostpointercapture') return;
        if (!image.isConnected || zoom !== tableZoom(image)) return stop();
        const size = pictureDragSize(drag, pointer, ratio);
        if (!size || Math.hypot(pointer.clientX - drag.x, pointer.clientY - drag.y) < 3) {
            guide.remove();
            return;
        }
        if (pointer.type === 'pointerup') {
            if (!available()) return;
            // A dirty properties panel owns its draft, including any pending replacement and alt text.
            if (pending) resizePicture(size);
            else openObjectEdit(node, image, { size });
            return;
        }
        const { left, top } = image.getBoundingClientRect();
        Object.assign(guide.style, {
            left: left + 'px', top: top + 'px',
            width: size.width * drag.scale + 'px', height: size.height * drag.scale + 'px',
        });
        label.textContent = `${formatDimension(size.width)} × ${formatDimension(size.height)} pt`;
        label.style.left = Math.max(4, Math.min(pointer.clientX + 12, window.innerWidth - 160)) + 'px';
        label.style.top = Math.max(4, pointer.clientY - 32) + 'px';
        if (!guide.isConnected) document.body.append(guide);
    };
    for (const type of ['pointermove', 'pointerup', 'pointercancel', 'lostpointercapture'])
        document.addEventListener(type, move, options);
    return stop;
}

function pictureDragSize(drag, pointer, ratio) {
    const x = (pointer.clientX - drag.x) / drag.scale;
    const y = (pointer.clientY - drag.y) / drag.scale;
    // Project the pointer movement onto the diagonal when the aspect ratio is locked.
    const heightDelta = ratio ? (x * ratio + y) / (ratio * ratio + 1) : y;
    return boundedPictureSize(drag.width + x, drag.height + heightDelta, ratio, false);
}

function lockPictureDimensions() {
    if (!objects.lock.checked || !objectDraft.dimension.validity.valid) return;
    const { dimension, ratio } = objectDraft;
    if (dimension === objects.width) objects.height.value = formatDimension(pictureDimension(dimension, 'width') / ratio);
    else objects.width.value = formatDimension(pictureDimension(dimension, 'height') * ratio);
}

function updatePictureSize() {
    const { picture } = objectDraft;
    for (const field of ['width', 'height']) {
        const input = objects[field];
        if (!input.validity.valid && input.valueAsNumber !== Number(objectDraft.initial[field])) return;
    }
    const width = pictureDimension(objects.width, 'width');
    const height = pictureDimension(objects.height, 'height');
    const scale = Math.min(4 / 3, 196 / picture.width, 104 / picture.height, 144 / height);
    authoring.frame.style.setProperty('--picture-preview-width', `${width * scale}px`);
    authoring.frame.style.setProperty('--picture-preview-ratio', `${width} / ${height}`);
    const size = `${formatDimension(width)} × ${formatDimension(height)} pt`;
    if (authoring.pictureSize.textContent !== size) authoring.pictureSize.textContent = size;
    objectDraft.previewDimensions = { width, height };
}

function boundedPictureSize(width, height, ratio, useWidth) {
    const clamp = (value, min, max) => Math.min(max, Math.max(min, value));
    if (ratio) {
        const min = Math.max(1, 1 / ratio);
        const max = Math.min(1440, 1440 / ratio);
        if (min > max) return;
        height = clamp(useWidth ? width / ratio : height, min, max);
        width = height * ratio;
    }
    return { width: clamp(width, 1, 1440), height: clamp(height, 1, 1440) };
}

function resizePicture(size, dimension = objects.height) {
    if (!size) return;
    objects.width.value = formatDimension(size.width);
    objects.height.value = formatDimension(size.height);
    objectDraft.dimension = dimension;
    updatePictureSize();
    updateObjectControls();
}

async function flushObjectChanges() {
    if (!await session.flush({ explicit: true })) {
        const message = session.saveBlock || controls.noticeText.textContent ||
            'Save the pending document changes before trying again.';
        throw new Error(message);
    }
}

function validReferenceText(text) {
    return text.length <= maxReferenceText && !/[\u0000-\u001f\u0085\u2028\u2029]/.test(text);
}

function validateReference(action) {
    const inputs = action === 'contents' ? references.rows.querySelectorAll('input')
        : action === 'caption' ? [captionEdit.prefix, captionEdit.text] : [references.text, references.page];
    for (const input of inputs) {
        if (input.type === 'number') {
            if (input.validity.valid && (!input.value || input.valueAsNumber <= 2147483647)) continue;
            objects.error.textContent = 'Enter a whole page number of 1 or more.';
        } else {
            if ((action === 'caption' || input.value.trim()) && validReferenceText(input.value)) continue;
            const message = 'Enter a single line of text with up to 2,048 characters and no tabs.';
            if (action === 'caption') {
                input.setAttribute('aria-invalid', 'true');
                captionEdit.error.textContent = input.getAttribute('aria-label') + ' · ' + message;
            } else objects.error.textContent = message;
        }
        input.focus();
        return false;
    }
    return true;
}

function referenceCommand(pending, change) {
    const { action, key, insert, snapshot } = pending;
    const current = referenceContext(key, action);
    const source = insert ? -1 : sourceByKey.get(action === 'contents' ? pending.entries[0].key : key);
    const rows = change.entries ?? (action === 'entry' ? [change] : []);
    if (dirty() || !objectEditsAvailable() || current?.snapshot !== snapshot || source == null ||
        rows.some(row => !current.targets.has(row.target) || !sourceByKey.has(row.target))) {
        pending.stale = true;
        throw new Error(action === 'caption' ? 'This caption changed or is no longer editable. Copy your draft before reopening the document.'
            : 'The headings or references changed. Review your edits, then reopen this panel.');
    }
    for (const row of rows) row.target = sourceByKey.get(row.target);
    const kind = { caption: 'editCaption', entry: 'editEntry', contents: 'setContents' }[action];
    return { kind, source, ...change };
}

async function saveAuthoring(pending, change) {
    await flushObjectChanges();
    const { key, target } = pending;
    const source = sourceByKey.get(key);
    const current = reviewBlock(key);
    if (dirty() || !objectEditsAvailable() || (key != null && !current) ||
        (!target && insertionMoved(pending)) ||
        (source == null && savedRevision.paragraphs.length && key != null) ||
        (target && (current?.block.attrs.layout !== target.layout || !sameObjectLayout(target.layout, source)))) {
        pending.stale = true;
        throw new Error('The insertion point or table changed. Reopen the document, then try again.');
    }
    if (!objects.dialog.open && pending.action?.startsWith('delete') && !directTableAction(pending.action)) {
        throw new Error('Undo is no longer available. Confirm deletion to continue.');
    }
    const command = change.tableEdit ?? change.pictureInsert;
    command.source = source ?? -1;
    if (pending.offset != null) command.offset = pending.offset;
    const data = await post(session, change);
    recordServerChange(data);
    installServerRevision(data);
    clearTableCell();
    return data;
}

async function submitObjectEdit(destination) {
    const pending = objectDraft;
    if (!pending || view.composing || pending.rich?.composing || pending.saving ||
        pending.kind === 'text' && !cellWritable(pending)) return;
    const removing = destination?.removePicture === true;
    if (removing) {
        if (!pending.confirmRemove || !canRemovePicture(pending) || objects.confirmRemove.disabled || objectChanged()) return;
    } else if (destination?.appendRow) {
        if (!canAppendRow(pending) || objectChanged()) return;
    } else if (pending.action === 'caption') {
        if (pending.stale || !objectEditsAvailable() || !objectChanged()) return;
    } else if ((pending.kind === 'text' ? cellEdit.apply : objects.apply).disabled) return;
    const { key, kind, layout, tableParagraph } = pending;
    const feedback = kind === 'text' ? cellEdit.error : pending.action === 'caption' ? captionEdit.error : objects.error;
    if (pending.authoring && !pending.target && insertionMoved(pending)) {
        feedback.textContent = 'The insertion point changed. Return to the original position or reopen this panel.';
        return;
    }
    const change = removing ? { delete: true } : pending.authoring ? authoringChange(pending) : objectValues(kind);
    if (!change) return;
    if (kind === 'style' && !validateStyleChanges(pending.initial, change)) return;
    if (kind === 'pageSetup' && !validatePageSetup(change)) return;
    if (kind === 'reference' && !validateReference(pending.action)) return;
    if (kind === 'picture' && !removing) {
        if (change.name === pending.initial.name) delete change.name;
        else if (!/\P{White_Space}/u.test(change.name) || change.name.length > 256 ||
            /[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u.test(change.name)) {
            feedback.textContent = 'Enter a valid picture name of 1 to 256 characters.';
            objects.name.focus();
            return;
        }
        if (change.alignment === pending.initial.alignment) delete change.alignment;
        else if (!['left', 'center', 'right'].includes(change.alignment)) {
            feedback.textContent = 'Choose left, center or right alignment.';
            objects.alignment.focus();
            return;
        }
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
        if (pending.image) change.data = pending.image.data;
    }
    pending.saving = true;
    if (kind !== 'text') updateReviewControls();
    feedback.textContent = '';
    updateObjectControls();
    try {
        if (pending.authoring) {
            const command = change.tableEdit ?? change.pictureInsert;
            const data = await saveAuthoring(pending, change);
            closeObjectEdit();
            objects.status.textContent = kind === 'upload' ? 'Picture inserted.'
                : kind === 'insertTable' || command.kind === 'insertNested' ? 'Table inserted.' : 'Table layout saved.';
            focusAuthoredBlock(pending, command, data);
            return;
        }
        await flushObjectChanges();
        if (kind === 'style') {
            const { definition, initial } = pending;
            if (dirty() || !objectEditsAvailable() || !sameDefinition(definition)) {
                pending.stale = true;
                throw new Error('This style changed or is no longer available. Review your edits before reopening it.');
            }
            const properties = styleChanges(initial, change);
            await saveStyle({ kind: 'updateStyle', id: definition.id, properties });
            closeObjectEdit();
            objects.status.textContent = definition.name + ' style updated.';
            return;
        }
        if (kind === 'reference') {
            const referenceEdit = referenceCommand(pending, change);
            const data = await post(session, { referenceEdit });
            recordServerChange(data);
            installServerRevision(data);
            clearTableCell();
            closeObjectEdit(keyForSource(referenceEdit.source), { focus: !destination?.blur });
            objects.status.textContent = pending.action === 'contents'
                ? change.entries.length ? 'Table of contents saved.' : 'Table of contents removed.'
                : pending.action === 'caption' ? 'Caption saved.' : 'Contents entry saved.';
            return;
        }
        if (kind === 'pageSetup') {
            const { story } = pending;
            const available = pageSetupAvailable();
            const target = story && available && pageStoryTarget(savedRevision.layout.page, story.kind, story.index === 0);
            if (dirty() || !objectEditsAvailable() || !available ||
                story && (target?.field !== story.field || target.scope !== story.scope) ||
                Object.entries(pending.initial).some(([field, value]) => savedRevision.layout.page[field] !== value)) {
                pending.stale = true;
                throw new Error('Page setup changed or is no longer available. Review your edits before reopening the document.');
            }
            for (const field of Object.keys(pageOptions)) {
                if (change[field] === pending.initial[field]) delete change[field];
            }
            const data = await post(session, { pageSetup: change });
            recordServerChange(data);
            installServerRevision(data);
            clearTableCell();
            closeObjectEdit(undefined, { focus: !story || document.activeElement === story.input });
            objects.status.textContent = story ? pageOptionLabels[story.kind + 'Text'] + ' saved.' : 'Page setup saved.';
            return;
        }
        // A text save can renumber source blocks. Resolve the saved source through
        // its editor key, then verify the object layout still matches the draft.
        const source = sourceByKey.get(key);
        const current = reviewBlock(key);
        if (dirty() || current?.block.attrs.layout !== layout || !sameObjectLayout(layout, source) ||
            !objectEditsAvailable()) {
            pending.stale = true;
            throw new Error('This object changed. Copy your draft, then reopen the document.');
        }
        if (destination?.appendRow) {
            const row = layout.table.rows.length;
            const data = await post(session, { tableEdit: { kind: 'insertRow', source, row, column: 0 } });
            const first = data.layout?.blocks[source]?.table?.rows[row]?.cells[0]?.paragraphs[0];
            recordServerChange(data);
            installServerRevision(data);
            closeObjectEdit(keyForSource(source), { destination: { tableParagraph: first?.tableParagraph } });
            objects.status.textContent = 'Table row inserted.';
            return;
        }
        const data = await post(session, { objectEdit: { source, tableParagraph, ...change } });
        recordServerChange(data);
        installServerRevision(data);
        closeObjectEdit(keyForSource(source), { destination });
        objects.status.textContent = kind === 'text' ? 'Table text saved.'
            : removing ? 'Picture removed.' : pending.image ? 'Picture replaced.' : 'Picture properties saved.';
    } catch (error) {
        pending.saveFailed = true;
        if (error.status === 409) {
            saveFailure = { conflict: true };
            showNotice('The document changed on the server. Reopen the document to continue editing.', { copy: kind === 'text' });
            feedback.textContent = 'The document changed on the server. Review your local edits before reopening the document.';
        } else {
            const message = error.status === 423 ? 'The document is locked. Close any active Word session and try again.'
                : session.recoveryMessage || error.message;
            if (session.recoveryMessage) showNotice();
            feedback.textContent = message;
        }
    } finally {
        if (objectDraft === pending) {
            pending.saving = false;
            if (removing) pending.confirmRemove = false;
            // A direct resize has no open panel. Keep its draft available for retry or recovery.
            if (kind === 'picture' && !objects.dialog.open) openObjectPanel(pending.trigger, 'right');
            if (kind !== 'text') updateReviewControls();
            updateObjectControls();
            if (pending.story) {
                if (!saveFailure && !session.recoveryMessage) showNotice(feedback.textContent);
                pending.story.input.focus();
            } else if (pending.action === 'caption') {
                if (!captionEdit.editor.contains(document.activeElement)) captionEdit.text.focus();
            } else if (kind === 'text') focusCellEditor();
            else if (!objects.dialog.contains(document.activeElement)) objects.cancel.focus();
        }
    }
}

function focusAuthoredBlock(pending, command, data) {
    if (command.kind === 'deleteTable') return;
    const source = pending.kind === 'layout' || command.offset === 0 ? command.source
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

for (const [control, kind] of [[authoring.insertTable, 'insertTable'], [authoring.insertPicture, 'upload']]) {
    control.addEventListener('click', () => openAuthoring(kind, control));
}
authoring.cellLayout.addEventListener('click', () => {
    if (authoring.cellLayout.hidden) return;
    openAuthoring('layout', selectedTableCell?.cell);
});
async function openTableLayout(trigger) {
    if (objectDraft?.kind === 'text') {
        const pending = objectDraft;
        const target = selectedTableCell;
        if (!cellWritable(pending) || pending.rich?.composing || pending.cell !== target?.cell) return;
        if (objectChanged()) {
            // The text save replaces the table DOM. Follow the saved paragraph
            // and verify its cell before offering structural changes.
            await submitObjectEdit();
            if (objectDraft === pending) return;
            const current = selectedTableCell;
            if (!current || current === target || objectDraft ||
                current.table.tableIndex !== target.table.tableIndex || current.row !== target.row ||
                current.column !== target.column || current.table.rows.length !== target.table.rows.length ||
                current.table.columns.length !== target.table.columns.length ||
                current.cell.rowSpan !== target.cell.rowSpan || current.cell.colSpan !== target.cell.colSpan) {
                showNotice('Table text saved. Select the cell again to change the table layout.');
                return;
            }
            if (trigger === target.cell) trigger = current.cell;
        } else closeObjectEdit(undefined, { focus: false });
    }
    openAuthoring('layout', trigger);
}
authoring.layout.addEventListener('click', () => {
    if (!authoring.layout.disabled) openTableLayout(authoring.layout);
});
cellEdit.layout.addEventListener('click', () => {
    if (!cellEdit.layout.hidden && !cellEdit.layout.disabled) openTableLayout(selectedTableCell?.cell);
});
window.addEventListener('scroll', positionCellActions, true);
window.addEventListener('resize', positionCellActions);
window.visualViewport?.addEventListener('scroll', positionCellActions);
window.visualViewport?.addEventListener('resize', positionCellActions);

const tableTextSelector = '[data-object-edit="text"]:not([inert] *)';
const tableEdgeHint = byId('word-table-edge');

function tableParagraphs(dom) {
    return [...(dom?.querySelectorAll(tableTextSelector) ?? [])];
}

function nextTableParagraph(trigger, backward, byCell = false) {
    const targets = tableParagraphs(trigger.closest('.word-table-wrap'));
    const index = targets.indexOf(trigger);
    if (index < 0) return;
    const step = backward ? -1 : 1;
    let next = index + step;
    if (byCell) {
        const cell = target => target?.closest('td, th');
        const current = cell(trigger);
        while (cell(targets[next]) === current) next += step;
        const destination = cell(targets[next]);
        while (backward && destination && cell(targets[next - 1]) === destination) next--;
    }
    return targets[next];
}

function canAppendRow(pending) {
    const table = pending?.layout?.table;
    if (!table?.canEditStructure || pending.kind !== 'text' || pending.stale || !objectEditsAvailable() ||
        selectedTableCell?.cell !== pending.cell || selectedTableCell.table !== table ||
        selectedTableCell.row !== table.rows.length - 1 || selectedTableCell.column !== table.columns.length - 1 ||
        table.rows.length >= 512 || (table.rows.length + 1) * table.columns.length > 4000) return false;
    return table.rows.every(row => row.cells.length === table.columns.length && row.cells.every(cell =>
        cell.rowSpan === 1 && cell.colSpan === 1 && !cell.nestedTables?.length &&
        cell.paragraphs.length === 1 && cell.paragraphs[0].canEditText === true && !cell.paragraphs[0].picture));
}

async function appendTableRow(pending) {
    if (objectChanged()) {
        // Text and row insertion are separate commits. Reopen the saved cell
        // so retrying a failed insertion never resubmits the text.
        const { table } = pending.layout;
        await submitObjectEdit({ tableParagraph: pending.tableParagraph });
        if (objectDraft === pending) return; // The text save failed.
        if (!canAppendRow(objectDraft) || objectDraft.layout.table.rows.length !== table.rows.length ||
            objectDraft.layout.table.columns.length !== table.columns.length) {
            showNotice('Table text saved. Check the table layout before inserting a row.');
            return;
        }
    }
    await submitObjectEdit({ appendRow: true });
}

function tableArrowDirection(event) {
    if (event.defaultPrevented || event.isComposing || event.keyCode === 229 ||
        event.shiftKey || event.altKey || event.ctrlKey || event.metaKey) return null;
    return event.key === 'ArrowUp' ? 'up' : event.key === 'ArrowDown' ? 'down' : null;
}

function openTableAtEdge(node, dom, direction) {
    const target = tableParagraphs(dom).at(direction === 'up' ? -1 : 0);
    if (!target) return false;
    openObjectEdit(node, target, { direction });
    return objectDraft?.trigger === target;
}

function focusPastTable(block, pos, dom, direction) {
    const { doc } = view.state;
    const backward = direction === 'up';
    let boundary = backward ? pos : pos + block.nodeSize;
    while (true) {
        const at = doc.resolve(boundary);
        const next = backward ? at.nodeBefore : at.nodeAfter;
        if (!next) break;
        const start = backward ? boundary - next.nodeSize : boundary;
        if (next.isTextblock) {
            const caret = start + 1 + (backward ? next.content.size : 0);
            view.focus();
            view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, caret)).scrollIntoView());
            return;
        }
        if (next.attrs.layout?.table && openTableAtEdge(next, view.nodeDOM(start), direction)) return;
        boundary += backward ? -next.nodeSize : next.nodeSize;
    }
    // At a document edge there may be no textblock to receive a caret.
    // Keep an exit point for focus without inserting a paragraph on an arrow key.
    const edge = tableParagraphs(dom).at(backward ? 0 : -1) ?? dom;
    edge.focus({ preventScroll: true });
    edge.dataset.tableEdge = direction;
    tableEdgeHint.textContent = backward ? 'Enter to write above the table' : 'Enter to write below the table';
    edge.addEventListener('blur', () => {
        delete edge.dataset.tableEdge;
        tableEdgeHint.textContent = '';
    }, { once: true });
}

function addTableParagraph(node, direction) {
    if (!canEdit || writeBlocked() || objectDraft || view.composing) return false;
    const table = reviewBlock(node.attrs.key);
    if (!table?.block.attrs.layout?.table) return false;
    const pos = direction === 'up' ? table.pos : table.pos + table.block.nodeSize;
    const tr = view.state.tr.insert(pos, schema.nodes.paragraph.create({ key: ++nextKey }));
    tr.setSelection(TextSelection.create(tr.doc, pos + 1));
    view.dispatch(closeHistory(tr).scrollIntoView());
    view.focus();
    return true;
}

function handleProtectedTableKey(node, dom, event) {
    const edge = event.target.dataset.tableEdge;
    if (edge && event.key === 'Enter' && !event.repeat && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey)
        return addTableParagraph(node, edge);
    const direction = tableArrowDirection(event);
    if (!direction || !canEdit || writeBlocked() || view.composing || document.getSelection()?.isCollapsed === false) return false;
    if (event.target === dom || edge) {
        return edge !== direction && openTableAtEdge(node, dom, direction);
    }
    if (authoringCell(event.target) === event.target) return openTableAtEdge(node, event.target, direction);
    const trigger = event.target.closest(tableTextSelector);
    if (!trigger) return false;
    const target = nextTableParagraph(trigger, direction === 'up');
    if (target) {
        openObjectEdit(node, target, { direction });
        return objectDraft?.trigger === target;
    }
    const block = reviewBlock(node.attrs.key);
    if (!block) return false;
    focusPastTable(block.block, block.pos, dom, direction);
    return true;
}

function atCellLineBoundary(rich, direction) {
    const backward = direction === 'up';
    if (!rich) return atTextareaLineBoundary(cellEdit.input, backward);
    const { $cursor } = rich.state.selection;
    if (!$cursor) return false;
    const text = $cursor.parent.textContent;
    const between = backward ? text.slice(0, $cursor.parentOffset) : text.slice($cursor.parentOffset);
    return !between.includes('\n') && rich.endOfTextblock(direction);
}

// Handle cell navigation before ProseMirror consumes Enter or Escape.
cellEdit.form.addEventListener('keydown', event => {
    if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return;
    const pending = objectDraft;
    if (pending?.kind !== 'text' || pending.rich?.composing) return;
    const { rich } = pending;
    const inText = rich ? rich.dom.contains(event.target) : event.target === cellEdit.input;
    if (event.ctrlKey || event.metaKey) {
        if (!rich || !inText || event.altKey) return;
        const key = event.key.toLowerCase();
        const mark = event.shiftKey ? key === 'x' && 'strike' : { b: 'bold', i: 'italic', u: 'underline' }[key];
        if (mark) {
            event.preventDefault();
            if (!event.repeat) toggleCellMark(mark);
        } else if (key === 'a' && !event.shiftKey) {
            event.preventDefault();
            const { doc, tr } = rich.state;
            rich.dispatch(tr.setSelection(TextSelection.create(doc, 1, doc.content.size - 1)));
        } else if (historyShortcut(event)) event.preventDefault();
        return;
    }
    if (event.altKey) {
        if (event.key === 'F10' && !event.shiftKey) {
            event.preventDefault();
            event.stopPropagation();
            const action = cellEdit.apply.disabled ? cellEdit.cancel : cellEdit.apply;
            if (!inText) focusCellEditor();
            else if (!action.disabled) action.focus({ preventScroll: true });
        }
        return;
    }
    if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        if (!pending.saving) closeObjectEdit();
        return;
    }
    if (!inText) return;
    const direction = tableArrowDirection(event);
    if (event.key === 'Tab' || direction) {
        const backward = direction ? direction === 'up' : event.shiftKey;
        if (direction && !atCellLineBoundary(rich, direction)) return;
        const target = nextTableParagraph(pending.trigger, backward, !direction);
        if (!target && !direction) {
            if (backward || !canAppendRow(pending)) return;
            event.preventDefault();
            if (!event.repeat && !pending.saving) void appendTableRow(pending);
            return;
        }
        const destination = { direction, tableParagraph: target ? Number(target.dataset.tableParagraph) : null };
        event.preventDefault();
        if (pending.saving) return;
        if (objectChanged()) {
            if (cellEdit.apply.disabled) cellEdit.error.textContent ||= 'Copy or cancel this draft before leaving this edit.';
            else void submitObjectEdit(destination);
        } else closeObjectEdit(pending.key, { destination });
    } else if (event.key === 'Enter' && (!event.shiftKey || rich)) {
        event.preventDefault();
        if (!event.shiftKey) applyCellText();
        else if (cellWritable(pending)) rich.dispatch(rich.state.tr.insertText('\n').scrollIntoView());
    }
}, true);
cellEdit.form.addEventListener('submit', event => {
    event.preventDefault();
    void submitObjectEdit();
});
cellEdit.input.addEventListener('input', () => {
    cellEdit.error.textContent = '';
    resizeCellEditor(objectDraft);
    updateObjectControls();
});
cellEdit.cancel.addEventListener('click', () => {
    if (!objectDraft.saving) closeObjectEdit();
});
document.addEventListener('click', event => {
    if (objectDraft?.kind !== 'text') return;
    const button = event.target.closest('button');
    if (objectDraft.rich && (controls.marks.includes(button) || button === controls.undo || button === controls.redo)) return;
    if (cellEdit.form.contains(event.target) || controls.notice.contains(event.target) ||
        authoring.cellLayout.contains(event.target) || authoring.layout.contains(event.target) ||
        event.target.closest('.library-link, [aria-controls="editor-recovery"]') || byId('editor-recovery')?.open) return;
    if (!objectDraft.saving && !objectChanged()) {
        closeObjectEdit(undefined, { focus: false });
        return;
    }
    event.preventDefault();
    event.stopPropagation();
    if (objectDraft.saving) return;
    cellEdit.error.textContent ||= 'Apply or cancel your changes before leaving this edit.';
    focusCellEditor();
}, true);
controls.editor.addEventListener('click', event => {
    if (!selectedTableCell || objectDraft?.kind === 'text' || authoringCell(event.target)) return;
    clearTableCell();
    updateAuthoringToolbar();
}, true);
controls.editor.addEventListener('focusin', event => {
    if (!selectedTableCell || objectDraft?.kind === 'text' || authoringCell(event.target)) return;
    clearTableCell();
    updateAuthoringToolbar();
}, true);
authoring.palette.addEventListener('click', event => {
    const button = event.target.closest('button[data-table-action]');
    if (button && !button.disabled) setTableAction(button.dataset.tableAction);
});
authoring.back.addEventListener('click', () => setTableAction(''));
authoring.file.addEventListener('cancel', event => {
    event.stopPropagation(); // Cancel the file chooser only, leaving an open picture editor intact.
    if (objectDraft?.kind === 'upload' && !objects.dialog.open && !objectDraft.fileSelected) closeObjectEdit();
});
authoring.file.addEventListener('change', () => {
    if (['upload', 'picture'].includes(objectDraft?.kind) && !authoring.file.disabled) void previewPicture();
});
authoring.resetPicture.addEventListener('click', () => {
    if (objectDraft?.kind !== 'picture' || authoring.resetPicture.disabled) return;
    objectDraft.read?.abort();
    objectDraft.read = objectDraft.image = null;
    objectDraft.fileSelected = false;
    authoring.file.value = '';
    objects.error.textContent = '';
    renderPicturePreview(objectDraft);
    updateObjectControls();
    authoring.file.focus();
});
authoring.resize.addEventListener('pointerdown', event => {
    if (objectDraft?.kind !== 'picture' || authoring.resize.disabled || objectDraft.drag || event.button !== 0) return;
    const { width, height } = objectDraft.previewDimensions;
    const scale = authoring.frame.getBoundingClientRect().width / width;
    if (!scale) return;
    objectDraft.drag = {
        id: event.pointerId, x: event.clientX, y: event.clientY, width, height, scale,
        values: objectValues('picture'), dimension: objectDraft.dimension,
    };
    event.preventDefault();
    authoring.resize.focus({ preventScroll: true });
    authoring.resize.setPointerCapture(event.pointerId);
});
authoring.resize.addEventListener('pointermove', event => {
    const drag = objectDraft?.drag;
    if (!drag || drag.id !== event.pointerId || authoring.resize.disabled) return;
    resizePicture(pictureDragSize(drag, event, objects.lock.checked && objectDraft.ratio));
});
authoring.resize.addEventListener('pointercancel', event => {
    const drag = objectDraft?.drag;
    if (!drag || drag.id !== event.pointerId) return;
    objects.width.value = drag.values.width;
    objects.height.value = drag.values.height;
    objectDraft.dimension = drag.dimension;
    objectDraft.drag = null;
    updatePictureSize();
    updateObjectControls();
});
for (const type of ['pointerup', 'lostpointercapture']) {
    authoring.resize.addEventListener(type, event => {
        if (objectDraft?.drag?.id === event.pointerId) objectDraft.drag = null;
    });
}
authoring.resize.addEventListener('keydown', event => {
    const { key } = event;
    if (objectDraft?.kind !== 'picture' || authoring.resize.disabled || objectDraft.drag ||
        !['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(key) ||
        event.altKey || event.ctrlKey || event.metaKey) return;
    const { width, height } = objectDraft.previewDimensions;
    const step = event.shiftKey ? 10 : 1;
    const horizontal = key === 'ArrowLeft' || key === 'ArrowRight';
    const delta = key === 'ArrowRight' || key === 'ArrowDown' ? step : -step;
    event.preventDefault();
    const size = boundedPictureSize(horizontal ? width + delta : width, horizontal ? height : height + delta,
        objects.lock.checked && objectDraft.ratio, horizontal);
    resizePicture(size, horizontal ? objects.width : objects.height);
});
objects.form.addEventListener('input', event => {
    if (!objectDraft || objectDraft.saving) return;
    if (objectDraft.kind === 'style') {
        objects.error.textContent = '';
        updateStyleFields(event.target);
        updateObjectControls();
        return;
    }
    if (objectDraft.kind === 'reference') {
        objects.error.textContent = '';
        updateObjectControls();
        return;
    }
    if (objectDraft.kind === 'pageSetup') {
        objects.error.textContent = '';
        updatePageFields(event.target);
        updateObjectControls();
        return;
    }
    if (objectDraft.authoring) {
        updateObjectControls();
        return;
    }
    if (event.target === objects.name || event.target === objects.alignment) {
        if (!objectDraft.saveFailed && !objectDraft.fileSelected) objects.error.textContent = '';
    } else if (event.target === objects.width || event.target === objects.height) {
        objectDraft.dimension = event.target;
        lockPictureDimensions();
    } else if (event.target === objects.lock) {
        lockPictureDimensions();
    }
    updatePictureSize();
    updateObjectControls();
});
objects.form.addEventListener('submit', event => {
    event.preventDefault();
    void submitObjectEdit();
});
objects.remove.addEventListener('click', () => {
    if (!objectDraft || !canRemovePicture(objectDraft) || objects.remove.disabled || objectChanged()) return;
    objectDraft.confirmRemove = true;
    updateObjectControls();
    objects.cancel.focus();
});
objects.confirmRemove.addEventListener('click', () => {
    void submitObjectEdit({ removePicture: true });
});
objects.cancel.addEventListener('click', () => {
    if (objectDraft && !objectDraft.saving) closeObjectEdit();
});
objects.dialog.addEventListener('cancel', event => {
    event.preventDefault();
    if (!objectDraft || objectDraft.saving) return;
    if (objectDraftHasEdits()) {
        objects.error.textContent ||= 'Choose Discard changes to close this draft.';
        objects.cancel.focus();
    } else {
        closeObjectEdit(undefined, { focus: !window.CellBridgePanel.redirected(objects.dialog) });
    }
});

async function submitReview(key, change, action, endKey) {
    if (reviewing || reconciling || objectDraft || !canReview || mode === 'viewing' || writeBlocked()) return;
    const isComment = change.kind === 'comment';
    if (isComment && (inlineDraft() || view.composing)) return;
    const pending = isComment ? commentDraft : draft;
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
        const anchor = isComment && commentAnchor();
        if (dirty() || source == null || !reviewBlock(pending?.key ?? key) || !canReview ||
            (isComment && !anchor) ||
            endKey !== undefined && endSource == null) {
            throw new Error('The paragraph changed. Check your edits before submitting.');
        }
        if (anchor) change = { ...change, start: anchor.start, length: anchor.length };
        const decision = change.kind === 'accept' || change.kind === 'reject'
            ? reviewDecisionPosition(source, change.id) : undefined;
        const data = await post(session, { review: { ...change, source, endSource } });
        let newComment;
        if (isComment) {
            const previousIds = new Set((savedRevision.comments ?? []).map(item => item.id));
            newComment = data.comments?.find(item =>
                item.parentId == null && item.source === source && !previousIds.has(item.id));
        }
        const suggestedIndex = inlineDraft() ? draft.index : null;
        if (pending) clearDraft(pending);
        const { selection } = view.state;
        recordServerChange(data);
        useRevision(data, { decision, newComment });
        replaceSavedDocument(data.paragraphs, doc => {
            if (suggestedIndex === null) return refreshedSelection(doc, selection);
            const pos = doc.resolve(0).posAtIndex(Math.min(suggestedIndex, doc.childCount));
            return Selection.near(doc.resolve(pos));
        });
        autosaved = false;
        saveFailure = null;
        recoveryParagraphs = undefined;
        session.setRecoveryNeeded(false);
        showNotice();
        updateDocumentDetails();
        review.status.textContent = isComment ? 'Comment posted.' : 'Review saved.';
        saved = { suggestedIndex };
    } catch (error) {
        const conflict = error.status === 409;
        if (conflict) saveFailure = { conflict: true };
        if (pending) session.setRecoveryNeeded(true);
        const message = error.status === 423 ? 'The document is locked. Close any active Word session and try again.' : error.message;
        const copyMessage = inlineDraft() ? `Copy the suggested ${suggestionLabel()} before reopening.` :
            pending ? 'Copy the review draft from its text field.' : '';
        if (session.recoveryMessage) showNotice(copyMessage);
        else showNotice([message, conflict ? copyMessage : ''].filter(Boolean).join(' '), { copy: inlineDraft() });
    } finally {
        reviewing = false;
        updateReviewControls();
        const keepFocus = !interaction.signal.aborted;
        stop();
        if (keepFocus && saved) {
            const focusPanel = saved.suggestedIndex === null && !review.panel.hidden;
            const nextCard = focusPanel && reviewCards.get(currentReviewItem);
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
    if ((next === 'editing' && !editingModeAvailable) || (next === 'suggesting' && !canReview)) return;
    mode = next;
    if (mode === 'viewing') showPanel(false);
    renderReviews();
    updateReviewControls();
    updateDocumentDetails();
    if (!saveFailure) showNotice();
}

review.mode.addEventListener('change', changeMode);
review.toggle.addEventListener('click', () => {
    if (!review.panel.hidden) return closeReviewPanel();
    if (panelDraft()) return focusReviewForm();
    showPanel(true);
    byId('review-heading').focus({ preventScroll: true });
});
review.close.addEventListener('click', closeReviewPanel);
review.filter.addEventListener('change', () => {
    const filter = review.filter.value;
    if (review.filter.disabled || !reviewLists[filter]?.length) {
        review.filter.value = reviewFilter;
        return;
    }
    if (filter === reviewFilter) return;
    renderReviewFilter(filter, currentReviewItem);
    const card = reviewCards.get(currentReviewItem);
    if (card) card.scrollIntoView?.({ block: 'nearest' });
    else byId('review-content').scrollTop = 0;
});
review.previous.addEventListener('click', () => navigateReview(-1, review.previous));
review.next.addEventListener('click', () => navigateReview(1, review.next));
review.comment.addEventListener('mousedown', event => event.preventDefault());
review.comment.addEventListener('click', addComment);
review.input.addEventListener('input', () => {
    updateReviewPanel();
    updateSaveLabel();
});
review.form.addEventListener('submit', event => {
    event.preventDefault();
    const pending = panelDraft();
    if (!pending || review.submit.disabled) return;
    void submitReview(pending.key, { ...pending.change, text: review.input.value });
});
review.cancel.addEventListener('click', () => {
    const pending = panelDraft();
    if (!pending || reviewing) return;
    const action = pending.change.kind;
    const card = reviewCards.get(currentReviewItem);
    clearDraft(pending);
    if (!saveFailure) showNotice();
    const trigger = action === 'comment' ? review.comment
        : card?.querySelector(`[data-review-action="${action}"]:enabled`);
    (trigger?.disabled ? byId('review-heading') : trigger ?? card ?? byId('review-heading')).focus({ preventScroll: true });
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
    if (paragraphDialog.open && changedParagraphFields.size) {
        event.preventDefault();
        confirmParagraphDiscard();
        return;
    }
    if (!draft && !reviewing && !objectDraft && !commentDraft) return;
    if (commentDraft && !panelDraftChanged() && !reviewing) {
        clearDraft(commentDraft);
        if (!draft && !objectDraft) return;
    }
    event.preventDefault();
    if (draft || commentDraft && !objectDraft) focusDraft();
    else if (objectDraft?.kind === 'text' && !objectDraft.saving) {
        cellEdit.error.textContent ||= 'Apply or cancel your changes before going back.';
        focusCellEditor();
    }
}, true);
function warnAboutDraft(event) {
    if (!reviewing && !draft && !(commentDraft && panelDraftChanged()) &&
        !(objectDraft && (objectDraft.saving || objectChanged())) && !(paragraphDialog.open && changedParagraphFields.size)) return;
    event.preventDefault();
    event.returnValue = 'Unsaved changes';
}

function historyShortcut(event) {
    if (!(event.ctrlKey || event.metaKey) || event.altKey || event.isComposing || view.composing) return false;
    const key = event.key.toLowerCase();
    if (key !== 'z' && (key !== 'y' || event.shiftKey)) return false;
    applyHistory(key === 'z' && !event.shiftKey);
    return true;
}

// A native jump to the beginning just after focus can look like a browser
// selection reset to ProseMirror. Record the keyboard move in editor state.
function documentEdge(atStart) {
    return (state, dispatch) => {
        const selection = atStart ? Selection.atStart(state.doc) : Selection.atEnd(state.doc);
        if (!(selection instanceof TextSelection)) return false;
        dispatch(state.tr.setSelection(selection).scrollIntoView());
        return true;
    };
}

function mountEditor(doc) {
    byId('suggest-help').textContent =
        'Edit text in consecutive editable paragraphs. Submit with Ctrl or ⌘ + Enter. Cancel with Esc.';
    const joinBackward = joinParagraphs('backward');
    const joinForward = joinParagraphs('forward');
    const inputCommands = {
        insertParagraph: enterParagraph, insertLineBreak,
        deleteContentBackward: joinBackward, deleteContentForward: joinForward,
    };
    const shortcuts = keymap({
        Enter: enterParagraph,
        'Shift-Enter': insertLineBreak,
        'Mod-Home': documentEdge(true),
        'Mod-End': documentEdge(false),
        Backspace: joinBackward,
        Delete: joinForward,
        'Mod-b': markCommand('bold'),
        'Mod-i': markCommand('italic'),
        'Mod-u': markCommand('underline'),
        'Mod-Space': clearDirectFormatting,
        'Shift-Mod-l': listCommand('bullet'),
        'Shift-Mod-8': listCommand('bullet'),
        'Shift-Mod-7': listCommand('ordered'),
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
        transformPastedHTML: cleanClipboardHTML,
        transformPasted(slice, _, plain) {
            if (plain) plainPastes.add(slice);
            return slice;
        },
        handlePaste: pasteContent,
        handleKeyDown(editor, event) {
            if (historyShortcut(event)) return true;
            if (formatPainter && event.key === 'Enter' && !event.isComposing && !editor.composing &&
                !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey) {
                paintSelection();
                return true;
            }
            if (!event.isComposing && !editor.composing && (window.CellBridgeCommands?.isLinkShortcut(event) ??
                (event.key.toLowerCase() === 'k' && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey))) {
                if (!event.repeat) openLink({ getBoundingClientRect: () => editor.coordsAtPos(editor.state.selection.head) });
                return true;
            }
            if (mode === 'editing' && event.key === 'Enter' && (event.ctrlKey || event.metaKey) &&
                !event.shiftKey && !event.altKey && !event.isComposing && !editor.composing) {
                if (!event.repeat) insertPageBreak(editor.state, editor.dispatch);
                return true;
            }
            const direction = tableArrowDirection(event);
            if (direction && canEdit && !writeBlocked() && !editor.composing &&
                document.getSelection()?.isCollapsed !== false) {
                const { doc, selection: { $cursor } } = editor.state;
                if ($cursor && $cursor.parent.isTextblock) {
                    const backward = direction === 'up';
                    const boundary = backward ? $cursor.before() : $cursor.after();
                    const adjacent = doc.resolve(boundary);
                    const table = backward ? adjacent.nodeBefore : adjacent.nodeAfter;
                    if (table?.attrs.layout?.table && editor.endOfTextblock(direction)) {
                        const pos = backward ? boundary - table.nodeSize : boundary;
                        if (openTableAtEdge(table, editor.nodeDOM(pos), direction)) return true;
                    }
                }
            }
            if (mode !== 'suggesting' || event.isComposing || editor.composing) return false;
            if (event.key === 'Enter') {
                if (event.ctrlKey || event.metaKey) submitSuggestion();
                else if (canSuggest()) replaceSuggestion(editor, event.shiftKey ? ['\n'] : ['', '']);
                return true;
            }
            if (canSuggest() && (event.key === 'Backspace' || event.key === 'Delete') &&
                suggestDelete(editor, event.key === 'Backspace')) return true;
            return false;
        },
        handleDOMEvents: {
            // ProseMirror cannot represent text positions inside a protected block.
            copy: () => Boolean(nativeProtectedSelection()),
            drop: (_, event) => { event.preventDefault(); return true; },
            beforeinput(editor, event) {
                if (event.inputType === 'historyUndo' || event.inputType === 'historyRedo') {
                    event.preventDefault();
                    if (event.cancelable && !event.isComposing) applyHistory(event.inputType === 'historyUndo');
                    return true;
                }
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
                else {
                    updateDraft();
                    updateHistoryButtons();
                }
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
                if (!transaction.getMeta(editorHistory) && transaction.getMeta('addToHistory') !== false) {
                    serverRedo.length = 0;
                    excludedRedo = 0;
                    // If ProseMirror trimmed its oldest events, earlier package
                    // restores would also discard the edits it can no longer undo.
                    if (undoDepth(state) < undoDepth(previous)) serverUndo.length = 0;
                }
                if (!saveFailure?.conflict) {
                    saveFailure = null;
                    showNotice();
                }
                updateDocumentDetails(previous.doc, edit);
                if (commentDraft) updateReviewPanel();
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
        if (reviewsBySource.size && !window.matchMedia('(max-width: 970px), (max-height: 420px)').matches) showPanel(true);
        updateReviewControls();
        mountEditor(baseline);
        updateDocumentDetails();
        updateToolbar();
        updateFindControls();
        updateSaveStatus();
        if (data.presenceScope) {
            session.collaborate({
                snapshot: () => savedRevision,
                busy: () => Boolean(draft || commentDraft || objectDraft || saving || reviewing || reconciling || writeBlocked() ||
                    view.composing || view.dragging || (canEdit && view.state.storedMarks) ||
                    paragraphDialog.open || linkDialog.open ||
                    controls.tools.querySelector(':is([role="combobox"], #word-style-expand)[aria-expanded="true"]')),
                load: signal => request({ signal }),
                install: installPeerRevision,
                onPeerChange(pending) {
                    peerRefreshPending = pending;
                    updateHistoryButtons();
                },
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
        if (event.detail > 0 || button.disabled) (objectDraft?.rich ?? view).focus();
    });
}

toolstrip.addEventListener('mousedown', event => {
    if (event.button === 0 && event.target.closest('button')) event.preventDefault();
});
bindCommand(controls.undo, () => applyHistory(true));
bindCommand(controls.redo, () => applyHistory(false));
controls.painter.addEventListener('click', toggleFormatPainter);
controls.editor.addEventListener('pointerup', event => {
    if (formatPainter && event.button === 0) paintSelection();
});
bindCommand(controls.clear, () => clearFormatting(view.state, view.dispatch));
bindCommand(controls.bullet, () => listCommand('bullet')(view.state, view.dispatch));
bindCommand(controls.ordered, () => listCommand('ordered')(view.state, view.dispatch));
bindCommand(controls.decreaseIndent, () => adjustParagraphIndent(-1));
bindCommand(controls.increaseIndent, () => adjustParagraphIndent(1));
controls.pageBreak.addEventListener('click', () => {
    if (insertPageBreak(view.state, view.dispatch)) view.focus();
});
for (const button of controls.marks) bindCommand(button, () => {
    if (objectDraft?.rich) toggleCellMark(button.dataset.mark);
    else markCommand(button.dataset.mark)(view.state, view.dispatch);
});
for (const button of controls.scripts) bindCommand(button, () => toggleScript(button.id));
for (const button of controls.alignments) bindCommand(button, () => changeParagraph('align', button.dataset.align));

// Keep focus on the combobox while ProseMirror holds the document selection.
function toolbarPicker(trigger, apply, columns = 1, action = null) {
    const list = byId(trigger.getAttribute('aria-controls'));
    const popup = list.closest('.toolbar-popup');
    const options = [...list.children];
    const enabled = option => option && option.getAttribute('aria-disabled') !== 'true';
    let active;

    function setSelected(matches) {
        const selected = options.find(matches);
        for (const option of options) option.setAttribute('aria-selected', String(option === selected));
        if (trigger.disabled) close();
        return selected;
    }

    function activate(option) {
        if (popup.hidden || !enabled(option)) return;
        active?.classList.remove('highlighted');
        active = option;
        option.classList.add('highlighted');
        trigger.setAttribute('aria-activedescendant', option.id);
        option.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
    }

    function position() {
        if (popup.hidden) return;
        const { left, right, bottom, top } = trigger.getBoundingClientRect();
        const strip = toolstrip.getBoundingClientRect();
        if (trigger.closest('[hidden]') || (strip.width && (right <= strip.left || left >= strip.right))) {
            close();
            return;
        }
        // The listbox lives outside the scrolling strip. Anchor it to the visible part of the trigger.
        const below = window.innerHeight - bottom - 13;
        const above = top - 13;
        const flip = popup.scrollHeight > below && above > below;
        popup.style.left = `${Math.max(8, Math.min(Math.max(left, strip.left), window.innerWidth - popup.offsetWidth - 8))}px`;
        popup.style.top = flip ? '' : `${bottom + 5}px`;
        popup.style.bottom = flip ? `${window.innerHeight - top + 5}px` : '';
        popup.style.maxHeight = `${Math.max(0, flip ? above : below)}px`;
    }

    function open() {
        if (trigger.disabled) return;
        trigger.focus();
        popup.hidden = false;
        trigger.setAttribute('aria-expanded', 'true');
        position();
        activate(list.querySelector('[aria-selected="true"]') ?? options.find(enabled));
    }

    function close() {
        popup.hidden = true;
        trigger.setAttribute('aria-expanded', 'false');
        trigger.removeAttribute('aria-activedescendant');
    }

    function choose(option) {
        if (trigger.disabled || !enabled(option)) return;
        close();
        apply(option);
        view.focus();
    }

    const steps = { ArrowDown: columns, ArrowUp: -columns, ArrowRight: 1, ArrowLeft: -1 };
    trigger.addEventListener('click', () => popup.hidden ? open() : close());
    trigger.addEventListener('keydown', event => {
        if (event.isComposing || event.ctrlKey || event.metaKey || trigger.disabled) return;
        const { key } = event;
        if (key === 'Escape' && !popup.hidden) {
            close();
            event.stopPropagation();
        } else if (key === 'Tab' && !popup.hidden && action && !event.shiftKey) {
            action.focus();
        } else if (key === 'Enter' || key === ' ') {
            if (popup.hidden) open();
            else if (enabled(active)) choose(active);
            else action?.focus();
        } else if (key === 'Home' || key === 'End' || Object.hasOwn(steps, key)) {
            const opening = popup.hidden;
            if (opening) open();
            const available = options.filter(enabled);
            if (key === 'Home') activate(available[0]);
            else if (key === 'End') activate(available.at(-1));
            else if (!opening) {
                const index = Math.max(0, Math.min(available.length - 1, available.indexOf(active) + steps[key]));
                activate(available[index]);
            }
        } else {
            return;
        }
        event.preventDefault();
    });
    list.addEventListener('mousedown', event => event.preventDefault());
    list.addEventListener('click', event => {
        const option = event.target.closest('[role="option"]');
        if (option && !popup.hidden) choose(option);
    });
    action?.addEventListener('keydown', event => {
        if (event.key === 'Escape') {
            close();
            trigger.focus();
            event.preventDefault();
            event.stopPropagation();
        } else if (event.key === 'Tab' && event.shiftKey) {
            trigger.focus();
            event.preventDefault();
        }
    });
    function dismiss(event) {
        if (!popup.hidden && !trigger.contains(event.target) && !popup.contains(event.target)) close();
    }
    document.addEventListener('pointerdown', dismiss, true);
    document.addEventListener('focusin', dismiss);
    toolstrip.addEventListener('scroll', position);
    window.addEventListener('resize', position);
    return { setSelected, close };
}

const linkDialog = byId('link-dialog');
const linkUrl = byId('link-url');
const linkText = byId('link-text');
const linkOpen = byId('link-open');
const linkError = byId('link-error');
let linkTarget;

function updateLinkShortcut() {
    const shortcut = window.CellBridgeCommands?.linkShortcut;
    if (!shortcut) return;
    controls.link.title = `Insert or edit hyperlink (${shortcut.label})`;
    controls.link.setAttribute('aria-keyshortcuts', shortcut.aria);
    byId('word-link-shortcut').textContent = shortcut.label;
}

document.addEventListener('editorcommandschemechange', updateLinkShortcut);
updateLinkShortcut();

function linkRange(state) {
    const { from, to, $cursor } = state.selection;
    const type = schema.marks.link;
    if (!$cursor) return { from, to, value: activeValue(state, type) };

    // A single link may span several Word runs with different formatting.
    const { parent, parentOffset } = $cursor;
    let { node, index, offset } = parent.childAfter(parentOffset);
    if (!node || !type.isInSet(node.marks)) {
        ({ node, index, offset } = parent.childBefore(parentOffset));
    }
    const mark = node && type.isInSet(node.marks);
    if (!mark) return { from, to, value: null };
    let start = $cursor.start() + offset;
    let end = start + node.nodeSize;
    for (let i = index - 1; i >= 0 && mark.isInSet(parent.child(i).marks); i--) start -= parent.child(i).nodeSize;
    for (let i = index + 1; i < parent.childCount && mark.isInSet(parent.child(i).marks); i++) end += parent.child(i).nodeSize;
    return { from: start, to: end, value: mark.attrs.value };
}

function currentLinkTarget(state) {
    return state.doc === linkTarget?.doc && state.selection.eq(linkTarget.selection);
}

function openLink(anchor) {
    const { state } = view;
    if (!canEdit || writeBlocked() || view.composing || protectedFormattingTarget(state) || !editableSelection(state).length) return;
    const { from, to, value } = linkRange(state);
    const inline = state.selection.$from.parent.isTextblock && state.selection.$from.sameParent(state.selection.$to);
    const text = inline ? state.doc.textBetween(from, to) : '';
    linkTarget = { doc: state.doc, selection: state.selection, from, to, value, text };
    byId('link-title').textContent = value ? 'Edit link' : 'Insert link';
    linkText.parentElement.hidden = !inline || /[\r\n]/.test(text);
    linkText.value = text;
    linkUrl.value = value === mixedValue ? '' : value ?? '';
    linkError.textContent = '';
    byId('link-remove').hidden = !value;
    linkOpen.hidden = !validLink(value);
    if (!linkOpen.hidden) linkOpen.href = value;
    controls.link.setAttribute('aria-expanded', 'true');
    window.CellBridgePanel.open(linkDialog, anchor);
    updateHistoryButtons();
    linkUrl.focus();
    linkUrl.select();
}

function closeLink(focus = true) {
    linkDialog.close();
    linkTarget = null;
    linkOpen.removeAttribute('href');
    controls.link.setAttribute('aria-expanded', 'false');
    updateHistoryButtons();
    if (focus) view.focus();
}

function applyLink(remove) {
    const { state } = view;
    if (!linkDialog.open || !currentLinkTarget(state) || !canEdit || writeBlocked() ||
        view.composing || protectedFormattingTarget(state)) return;
    const { from, to, value, text } = linkTarget;
    const link = remove ? null : linkUrl.value.trim();
    if (!remove && !validLink(link)) {
        linkError.textContent = link.length > 4096 ? 'Use a web address of up to 4,096 characters.'
            : 'Enter a full http:// or https:// web address without sign-in details.';
        linkUrl.focus();
        return;
    }
    const tr = state.tr;
    const label = linkText.parentElement.hidden ? text : linkText.value || link;
    if (!remove && label !== text) {
        const marks = from === to ? state.storedMarks ?? state.selection.$from.marks() : state.doc.resolve(from).nodeAfter.marks;
        const linked = schema.marks.link.create({ value: link }).addToSet(marks);
        tr.replaceWith(from, to, schema.text(label, linked));
        tr.setSelection(TextSelection.create(tr.doc, from + label.length));
    } else if (link !== value) {
        applyTextFormatting(tr, { link }, from, to);
    }
    closeLink(false);
    if (tr.docChanged) view.dispatch(closeHistory(tr).scrollIntoView());
    view.focus();
}

controls.link.addEventListener('click', () => openLink(controls.link));
byId('link-form').addEventListener('submit', event => {
    event.preventDefault();
    applyLink(false);
});
linkUrl.addEventListener('input', () => {
    linkError.textContent = '';
    linkOpen.hidden = linkUrl.value !== linkTarget?.value;
});
byId('link-remove').addEventListener('click', () => applyLink(true));
byId('link-cancel').addEventListener('click', () => closeLink());
linkDialog.addEventListener('cancel', event => {
    event.preventDefault();
    closeLink(!window.CellBridgePanel.redirected(linkDialog));
});

const highlightPicker = toolbarPicker(controls.highlight, option => {
    formatCommand({ highlight: option.dataset.highlight })(view.state, view.dispatch);
}, 4);
const paragraphSettings = byId('paragraph-settings');
const spacingPicker = toolbarPicker(controls.spacing, option =>
    changeParagraph('lineSpacing', option.dataset.spacing === 'inherit' ? null : Number(option.dataset.spacing)),
    1, paragraphSettings);
const spacingValue = byId('spacing-value');
const paragraphDialog = byId('paragraph-dialog');
const paragraphForm = byId('paragraph-form');
const paragraphCancel = byId('paragraph-cancel');
const paragraphError = byId('paragraph-error');
const paragraphLineRule = byId('paragraph-line-rule');
const paragraphLineValue = byId('paragraph-line-value');
const paragraphPageBreak = byId('paragraph-page-break');
const paragraphFields = new Map(Object.entries(paragraphMeasures).map(([field, name]) => [field, byId('paragraph-' + name)]));
const changedParagraphFields = new Set();
let paragraphDialogTarget;

function updateParagraphLineField() {
    const rule = paragraphLineRule.value;
    const points = pointSpacingRules.has(rule);
    const units = points ? 20 : 240;
    const enabled = !paragraphLineRule.disabled && (points || rule === 'multiple');
    byId('paragraph-line-field').hidden = !enabled;
    byId('paragraph-line-unit').textContent = points ? 'Amount (pt)' : 'Lines';
    paragraphLineValue.disabled = !enabled;
    paragraphLineValue.required = enabled;
    paragraphLineValue.min = 1 / units;
    paragraphLineValue.max = maxTwips / units;
}

function openParagraphSettings() {
    spacingPicker.close();
    if (paragraphDialog.open) {
        paragraphCancel.focus();
        return;
    }
    if (objectDraft) return;
    const { state } = view;
    if (!canEdit || writeBlocked() || view.composing || protectedFormattingTarget(state)) return;
    const blocks = editableSelection(state).map(({ block }) => block.attrs);
    if (!blocks.length) return;
    const first = blocks[0];
    const locked = name => blocks.some(attrs => attrs.settingLocks & settingLocks[name]);
    const shared = read => blocks.every(attrs => read(attrs) === read(first)) ? read(first) : mixedValue;
    for (const [name, input] of paragraphFields) {
        const values = shared(attrs => attrs.settings?.[name] ?? null);
        const inherited = shared(({ layout }) => (layout?.paragraph?.inherited ?? layout?.paragraph)?.[paragraphMeasures[name]]);
        input.disabled = locked(name);
        input.value = typeof values === 'number' ? values / 20 : '';
        input.dataset.stylePlaceholder = Number.isFinite(inherited) ? `${inherited} pt from style` : 'Use style';
        input.placeholder = input.disabled ? 'Imported setting' : values === mixedValue ? 'Mixed'
            : input.dataset.stylePlaceholder;
        input.min = name === 'beforeTwips' || name === 'afterTwips' ? 0 : minTwips / 20;
        input.max = maxTwips / 20;
    }
    const mixedLine = blocks.some(attrs => !sameSpacing(attrs, first));
    paragraphLineRule.disabled = locked('line');
    paragraphLineRule.value = paragraphLineRule.disabled || mixedLine ? 'mixed'
        : first.lineRule ?? (first.lineSpacing == null ? 'style' : 'multiple');
    paragraphLineRule.options[0].text = paragraphLineRule.disabled ? 'Imported setting' : 'Mixed';
    const lineValue = first.lineTwips == null ? first.lineSpacing : first.lineTwips / 20;
    paragraphLineValue.value = mixedLine || lineValue == null ? '' : lineValue;
    const pageBreak = shared(attrs => attrs.settings?.pageBreakBefore ?? null);
    paragraphPageBreak.disabled = locked('pageBreakBefore');
    paragraphPageBreak.value = paragraphPageBreak.disabled || pageBreak === mixedValue ? 'mixed'
        : pageBreak == null ? 'style' : String(pageBreak);
    paragraphPageBreak.options[0].text = paragraphPageBreak.disabled ? 'Imported setting' : 'Mixed';
    changedParagraphFields.clear();
    paragraphDialogTarget = { doc: state.doc, selection: state.selection };
    updateParagraphLineField();
    paragraphCancel.textContent = 'Cancel';
    paragraphError.textContent = '';
    window.CellBridgePanel.open(paragraphDialog, controls.spacing, { keepOpen: () => changedParagraphFields.size > 0 });
    updateHistoryButtons();
    window.addEventListener('beforeunload', warnAboutDraft);
    paragraphDialog.querySelector(':is(input, select):enabled:not([hidden] *)')?.focus();
}

function closeParagraphSettings() {
    const redirected = window.CellBridgePanel.redirected(paragraphDialog);
    paragraphDialogTarget = null;
    paragraphDialog.close();
    updateHistoryButtons();
    if (!draft && !reviewing && !objectDraft && !commentDraft) window.removeEventListener('beforeunload', warnAboutDraft);
    if (!redirected) view.focus();
}

function confirmParagraphDiscard() {
    paragraphError.textContent ||= 'Choose Discard changes to close this draft.';
    paragraphCancel.focus();
}

paragraphSettings.addEventListener('click', openParagraphSettings);
paragraphCancel.addEventListener('click', closeParagraphSettings);
paragraphDialog.addEventListener('cancel', event => {
    event.preventDefault();
    if (changedParagraphFields.size) confirmParagraphDiscard();
    else closeParagraphSettings();
});
for (const event of ['input', 'change']) {
    paragraphForm.addEventListener(event, ({ target }) => {
        changedParagraphFields.add(target);
        paragraphCancel.textContent = 'Discard changes';
        if (target.dataset.stylePlaceholder) target.placeholder = target.dataset.stylePlaceholder;
        if (target === paragraphLineRule) updateParagraphLineField();
    });
}
byId('paragraph-reset').addEventListener('click', () => {
    paragraphCancel.textContent = 'Discard changes';
    for (const input of paragraphFields.values()) {
        if (input.disabled) continue;
        input.value = '';
        input.placeholder = input.dataset.stylePlaceholder;
        changedParagraphFields.add(input);
    }
    for (const select of [paragraphLineRule, paragraphPageBreak]) {
        if (select.disabled) continue;
        select.value = 'style';
        changedParagraphFields.add(select);
    }
    updateParagraphLineField();
});
paragraphForm.addEventListener('submit', event => {
    event.preventDefault();
    if (!paragraphDialog.open || !paragraphForm.reportValidity()) return;
    const { state } = view;
    if (!canEdit || writeBlocked() || view.composing || state.doc !== paragraphDialogTarget?.doc ||
        !state.selection.eq(paragraphDialogTarget.selection)) {
        paragraphError.textContent = 'The selection or document changed. Reopen paragraph settings for the current selection.';
        return;
    }
    const changed = input => !input.disabled && changedParagraphFields.has(input);
    const units = (input, scale) => input.value === '' ? null
        : Math.sign(input.valueAsNumber) * Math.round(Math.abs(input.valueAsNumber) * scale) || 0;
    const settings = {};
    for (const [name, input] of paragraphFields) {
        if (changed(input)) settings[name] = units(input, 20);
    }
    if (changed(paragraphPageBreak)) {
        settings.pageBreakBefore = paragraphPageBreak.value === 'style' ? null : paragraphPageBreak.value === 'true';
    }
    let spacing;
    if (changed(paragraphLineRule) || changed(paragraphLineValue)) {
        const rule = paragraphLineRule.value;
        spacing = { lineSpacing: null, lineRule: null, lineTwips: null };
        if (rule === 'multiple') spacing.lineSpacing = units(paragraphLineValue, 240) / 240;
        else if (pointSpacingRules.has(rule)) {
            spacing.lineRule = rule;
            spacing.lineTwips = units(paragraphLineValue, 20);
        }
    }
    closeParagraphSettings();
    editParagraphLayout(attrs => ({ ...attrs, ...spacing, settings: directParagraphSettings({ ...attrs.settings, ...settings }) }));
});
for (const swatch of byId('highlight-options').querySelectorAll('.highlight-swatch')) {
    swatch.style.setProperty('--swatch-color', highlightColors[swatch.dataset.highlight]);
}

const editStyle = byId('word-style-edit');
const styleFields = byId('word-style-fields');
const styleInputs = Object.fromEntries([...styleFields.querySelectorAll('input, select')].map(input => [input.name, input]));
const borderSides = ['left', 'bottom'];

function styleValues() {
    return Object.fromEntries(Object.entries(styleInputs).map(([field, input]) => [field,
        input.type === 'checkbox' ? input.checked : input.type === 'number' && input.value ? input.valueAsNumber : input.value]));
}

function styleChanges(initial, values) {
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

function validateStyleChanges(initial, values) {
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

function stylePreview(element, paragraph, align) {
    const { font, size, bold, italic, color, fill, leftBorder, bottom } = paragraph ?? {};
    element.style.cssText = paragraphStyle({ font, bold, italic, color, fill,
        leftBorder: leftBorder && { ...leftBorder, space: 3 }, bottom: bottom && { ...bottom, space: 1 } });
    element.style.setProperty('--sample-size', (size || 11) + 'pt');
    element.style.textAlign = validAlignment(align);
}

function updateStyleFields(target) {
    const { lineRule, line, shaded, fill } = styleInputs;
    const points = pointSpacingRules.has(lineRule.value);
    const original = objectDraft.initial;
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

function openStyleEditor(definition) {
    if (!definition?.editable || !canEdit || !objectEditsAvailable() || objectDraft || view.composing ||
        paragraphDialog.open || !sameDefinition(definition)) return;
    collapseStyleGallery();
    const paragraph = definition.paragraph ?? {};
    styleInputs.outlineLevel.disabled = styleInputs.outlineLevel.parentElement.hidden = !definition.canEditOutlineLevel;
    const values = {
        outlineLevel: paragraph.outlineLevel ?? 0,
        font: paragraph.font, size: paragraph.size, bold: paragraph.bold, italic: paragraph.italic,
        color: paragraph.color ?? '#000000', align: validAlignment(definition.align),
        before: paragraph.before, after: paragraph.after, keepNext: paragraph.keepNext, keepLines: paragraph.keepLines,
        pageBreakBefore: paragraph.breakBefore, shaded: Boolean(paragraph.fill), fill: paragraph.fill ?? '#ffffff',
        lineRule: paragraph.exactLineHeight ? 'exact' : paragraph.minimumLineHeight ? 'atLeast'
            : paragraph.lineHeight ? 'multiple' : 'inherit',
        line: paragraph.exactLineHeight ?? paragraph.minimumLineHeight ?? Number((paragraph.lineHeight ?? 1).toFixed(4)),
    };
    for (const side of borderSides) {
        const border = side === 'left' ? paragraph.leftBorder : paragraph.bottom;
        values[side + 'Width'] = border?.width ?? 0;
        values[side + 'Color'] = border?.color ?? values.color;
        values[side + 'Space'] = border?.space ?? 0;
    }
    for (const [field, input] of Object.entries(styleInputs)) {
        if (input.type === 'checkbox') input.checked = Boolean(values[field]);
        else input.value = values[field] ?? '';
    }
    for (const section of styleFields.querySelectorAll('details')) section.open = false;
    objectDraft = { kind: 'style', trigger: editStyle, definition, initial: styleValues() };
    objects.pictureFields.hidden = authoring.tableFields.hidden = authoring.palette.hidden = authoring.uploadFields.hidden = true;
    objects.title.textContent = 'Edit style · ' + definition.name;
    objects.error.textContent = objects.status.textContent = '';
    objects.dialog.setAttribute('aria-describedby', 'word-style-help');
    editStyle.setAttribute('aria-expanded', 'true');
    styleFields.hidden = false;
    byId('word-style-preview').textContent = definition.name;
    updateStyleFields();
    updateReviewControls();
    updateObjectControls();
    editStyle.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
    openObjectPanel(editStyle);
    styleInputs.font.focus();
    styleInputs.font.select();
}

async function saveStyle(styleEdit) {
    const data = await post(session, { styleEdit });
    recordServerChange(data);
    installServerRevision(data);
    clearTableCell();
}

function sameDefinition(definition) {
    return JSON.stringify(nativeStyles.get(definition.id)) === JSON.stringify(definition);
}

async function applyStyle(definition) {
    const { state } = view;
    const blocks = editableSelection(state);
    if (!canEdit || !objectEditsAvailable() || objectDraft || view.composing || !definition.canApply ||
        protectedFormattingTarget(state) || !blocks.length || !blocks.every(canStyleBlock)) return;
    const keys = blocks.map(({ block }) => block.attrs.key);
    if (!dirty() && blocks.every(({ block }) => selectedStyleId(block) === definition.id)) return;
    reviewing = true;
    updateReviewControls();
    try {
        await flushObjectChanges();
        // A text save can renumber paragraphs or replace them during reconciliation.
        const sources = keys.map(key => sourceByKey.get(key));
        if (dirty() || !objectEditsAvailable() || !sameDefinition(definition) || sources.some(source =>
            !Number.isSafeInteger(source) || !savedRevision.layout.blocks[source]?.paragraph?.canApplyStyle)) {
            throw new Error('The paragraphs or style changed. Select the text again and retry.');
        }
        if (sources.every(source => savedRevision.layout.blocks[source].paragraph.styleId === definition.id)) return;
        await saveStyle({ kind: 'applyStyle', id: definition.id, sources });
        objects.status.textContent = definition.name + ' style applied.';
    } catch (error) {
        if (dirty() && saveFailure) return;
        if (error.status === 409) {
            saveFailure = { conflict: true };
            showNotice('The document changed on the server. Reopen the document to continue editing.');
        } else showNotice(session.recoveryMessage ? '' : error.message);
    } finally {
        reviewing = false;
        updateReviewControls();
        if (document.activeElement === document.body && editorIsEditable()) view.focus();
    }
}

const styleGallery = byId('word-style-gallery');
const styleGroup = styleGallery.parentElement;
const basicStyles = [...styleGallery.children];
let styleButtons = basicStyles;
let nativeStyles = new Map();
let currentStyle = styleButtons[0];
let galleryState;
let protectedStyleBlock;

function renderStyleGallery(styles) {
    if (styles.length === nativeStyles.size &&
        styles.every((style, index) => style.id === styleButtons[index].dataset.style && sameDefinition(style))) return;
    collapseStyleGallery();
    nativeStyles = new Map(styles.map(style => [style.id, style]));
    styleGallery.toggleAttribute('data-native', !!styles.length);
    editStyle.hidden = !styles.length;
    galleryState = null;
    currentStyle = null;
    if (!styles.length) {
        styleButtons = basicStyles;
        styleGallery.replaceChildren(...styleButtons);
        return;
    }
    const tiles = styles.map(style => {
        const tile = document.createElement('div');
        tile.className = 'word-style-tile';
        const button = document.createElement('button');
        button.type = 'button';
        button.dataset.style = style.id;
        // Only well-known commands have persistent IDs in the command palette.
        if (['Normal', 'Heading1', 'Heading2', 'Heading3', 'Quote'].includes(style.id)) {
            button.id = 'style-' + style.id.toLowerCase();
        }
        button.title = button.ariaLabel = 'Apply ' + style.name + ' style';
        const sample = document.createElement('span');
        sample.textContent = style.name;
        stylePreview(sample, style.paragraph, style.align);
        button.append(sample);
        const edit = editStyle.cloneNode(true);
        edit.removeAttribute('id');
        edit.removeAttribute('aria-expanded');
        edit.dataset.editStyle = style.id;
        edit.hidden = true;
        edit.tabIndex = -1;
        edit.title = edit.ariaLabel = 'Edit ' + style.name + ' style';
        tile.append(button, edit);
        return tile;
    });
    styleButtons = tiles.map(tile => tile.firstElementChild);
    styleGallery.replaceChildren(...tiles);
}

function selectedStyleId(block) {
    const { key, style, layout } = block.attrs;
    if (!nativeStyles.size) return style;
    const source = sourceByKey.get(key);
    const saved = savedRevision.layout.blocks[source]?.paragraph;
    const projection = savedRevision.paragraphs[source];
    if (saved?.styleId && (projection?.source !== source || projection.style === style)) return saved.styleId;
    if (layout?.paragraph?.styleId && source == null) return layout.paragraph.styleId;
    return styleButtons.find(button => button.dataset.style.toLowerCase() === style)?.dataset.style;
}

function canStyleBlock({ block }) {
    if (block.attrs.list || !block.isTextblock) return false;
    const source = sourceByKey.get(block.attrs.key);
    // Newly inserted text gets its source and eligibility during the preflight save.
    return source == null || savedRevision.layout.blocks[source]?.paragraph?.canApplyStyle === true;
}

function galleryTarget(button) {
    if (!button?.disabled) return button;
    const edit = button.nextElementSibling;
    if (styleGallery.hasAttribute('data-expanded') && edit?.dataset.editStyle && !edit.disabled) return edit;
}

function styleTabStop() {
    return galleryTarget(currentStyle) ?? galleryTarget(styleButtons.find(galleryTarget));
}

function setStyleTabStop(button) {
    for (const item of styleButtons) {
        item.tabIndex = item === button ? 0 : -1;
        if (nativeStyles.size) {
            const edit = item.nextElementSibling;
            edit.tabIndex = item === button || edit === button ? 0 : -1;
        }
    }
}

function revealCurrentStyle() {
    if (!currentStyle || styleGallery.hasAttribute('data-expanded')) return;
    const clip = styleGallery.getBoundingClientRect();
    const bounds = currentStyle.getBoundingClientRect();
    if (bounds.left < clip.left) styleGallery.scrollLeft += bounds.left - clip.left;
    else if (bounds.right > clip.right) styleGallery.scrollLeft += bounds.right - clip.right;
}

function collapseStyleGallery(restoreFocus = false) {
    if (!styleGallery.hasAttribute('data-expanded')) return;
    if (styleGallery.hasAttribute('popover')) {
        styleGallery.hidePopover();
        styleGallery.removeAttribute('popover');
    }
    styleGallery.removeAttribute('data-expanded');
    if (nativeStyles.size) for (const button of styleButtons) button.nextElementSibling.hidden = true;
    controls.style.setAttribute('aria-expanded', 'false');
    controls.style.setAttribute('aria-label', 'Expand paragraph styles');
    controls.style.title = 'Expand paragraph styles';
    setStyleTabStop(styleTabStop());
    revealCurrentStyle();
    if (restoreFocus) controls.style.focus({ preventScroll: true });
}

function positionStyleGallery() {
    if (!styleGallery.hasAttribute('data-expanded')) return;
    const anchor = controls.style.getBoundingClientRect();
    const strip = toolstrip.getBoundingClientRect();
    if (strip.width && (anchor.right <= strip.left || anchor.left >= strip.right)) {
        collapseStyleGallery(styleGallery.contains(document.activeElement));
        return;
    }
    const left = Math.max(styleGroup.getBoundingClientRect().left, strip.left);
    const below = window.innerHeight - anchor.bottom - 13;
    const above = anchor.top - 13;
    const flip = styleGallery.scrollHeight > below && above > below;
    const height = Math.max(0, flip ? above : below);
    styleGallery.style.setProperty('--gallery-height', `${height}px`);
    styleGallery.style.setProperty('--gallery-left', `${Math.max(8, Math.min(left, window.innerWidth - styleGallery.offsetWidth - 8))}px`);
    styleGallery.style.setProperty('--gallery-top', `${flip ? anchor.top - 5 - styleGallery.offsetHeight : anchor.bottom + 5}px`);
}

function expandStyleGallery() {
    if (controls.style.disabled) return;
    if (!styleGallery.hasAttribute('data-expanded')) {
        styleGallery.setAttribute('data-expanded', '');
        if (nativeStyles.size) for (const button of styleButtons) button.nextElementSibling.hidden = false;
        if (typeof styleGallery.showPopover === 'function') {
            styleGallery.setAttribute('popover', 'manual');
            styleGallery.showPopover();
        }
        controls.style.setAttribute('aria-expanded', 'true');
        controls.style.setAttribute('aria-label', 'Collapse paragraph styles');
        controls.style.title = 'Collapse paragraph styles';
        positionStyleGallery();
    }
    if (styleGallery.hasAttribute('data-expanded')) (styleTabStop() ?? controls.style).focus();
}

controls.style.addEventListener('click', () => {
    if (styleGallery.hasAttribute('data-expanded')) collapseStyleGallery(true);
    else expandStyleGallery();
});
editStyle.addEventListener('click', () => openStyleEditor(nativeStyles.get(currentStyle?.dataset.style)));
styleGallery.addEventListener('click', event => {
    const button = event.target.closest('button');
    if (!button || button.disabled) return;
    if (button.dataset.editStyle) {
        openStyleEditor(nativeStyles.get(button.dataset.editStyle));
        return;
    }
    collapseStyleGallery();
    view.focus();
    if (nativeStyles.size) void applyStyle(nativeStyles.get(button.dataset.style));
    else changeParagraph('style', button.dataset.style);
});
styleGallery.addEventListener('focusin', event => setStyleTabStop(event.target));
styleGallery.addEventListener('wheel', event => {
    if (styleButtons.length < 2 || controls.style.disabled || event.ctrlKey || event.shiftKey || event.metaKey || event.deltaX || !event.deltaY ||
        styleGallery.hasAttribute('data-expanded')) return;
    const step = Math.sign(event.deltaY);
    const room = step > 0 ? styleGallery.scrollWidth - styleGallery.clientWidth - styleGallery.scrollLeft
        : styleGallery.scrollLeft;
    if (room < 1) return;
    event.preventDefault();
    styleGallery.scrollLeft += step * (styleButtons[1].offsetLeft - styleButtons[0].offsetLeft);
}, { passive: false });
styleGroup.addEventListener('keydown', event => {
    if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
    const { key, target } = event;
    const button = target.dataset.editStyle ? target.previousElementSibling : target;
    if (key === 'Escape' && styleGallery.hasAttribute('data-expanded')) {
        collapseStyleGallery(true);
        event.stopPropagation();
    } else if (key === 'ArrowDown' && target === controls.style) {
        expandStyleGallery();
    } else if (key === 'F2' && button.dataset.style && nativeStyles.size) {
        openStyleEditor(nativeStyles.get(button.dataset.style));
    } else if (styleButtons.includes(button) && (['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(key) ||
        ['ArrowDown', 'ArrowUp'].includes(key) && styleGallery.hasAttribute('data-expanded'))) {
        const columns = ['ArrowDown', 'ArrowUp'].includes(key)
            ? styleButtons.filter(item => item.offsetTop === styleButtons[0].offsetTop).length : 1;
        const step = ['ArrowLeft', 'ArrowUp', 'End'].includes(key) ? -columns : columns;
        let next = key === 'Home' ? 0 : key === 'End' ? styleButtons.length - 1 : styleButtons.indexOf(button) + step;
        if (key === 'ArrowDown') next = Math.min(next, styleButtons.length - 1);
        while (styleButtons[next] && !galleryTarget(styleButtons[next])) next += step;
        const item = styleButtons[next];
        if (target.dataset.editStyle && item && !item.nextElementSibling.disabled) item.nextElementSibling.focus();
        else galleryTarget(item)?.focus();
    } else {
        return;
    }
    event.preventDefault();
});
function dismissStyleGallery(event) {
    if (!styleGroup.contains(event.target)) collapseStyleGallery();
}
document.addEventListener('pointerdown', dismissStyleGallery, true);
document.addEventListener('focusin', dismissStyleGallery);
toolstrip.addEventListener('scroll', positionStyleGallery, { passive: true });
window.addEventListener('resize', () => {
    positionStyleGallery();
    revealCurrentStyle();
});

function updateStyle(blocks, enabled, layoutEnabled) {
    const native = nativeStyles.size > 0;
    if (native) {
        // A protected preview has native focus while the editor retains its last
        // text caret. Carry that preview into the gallery so it cannot style the caret.
        if (!styleGroup.contains(document.activeElement) && !document.activeElement.closest('.editor-command-panel')) {
            const preview = protectedPreview(document.activeElement);
            protectedStyleBlock = preview && view.state.doc.nodeAt(view.posAtDOM(preview, 0));
        }
        if (protectedStyleBlock) blocks = [{ block: protectedStyleBlock }];
    }
    const first = blocks.length ? selectedStyleId(blocks[0].block) : null;
    const id = blocks.every(({ block }) => selectedStyleId(block) === first) ? first : null;
    const writable = native ? canEdit && !objectDraft && objectEditsAvailable() : enabled;
    const applicable = native && layoutEnabled && writable && blocks.every(canStyleBlock);
    // Avoid rewriting every preview and tab stop on each text transaction.
    if (galleryState?.id === id && galleryState?.writable === writable && galleryState?.applicable === applicable) return;
    galleryState = { id, writable, applicable };
    const selected = styleButtons.find(button => button.dataset.style === id);
    controls.style.disabled = !writable;
    controls.style.setAttribute('aria-description', selected || id ? 'Current style: ' + (selected?.textContent ?? id) : 'Mixed styles');
    controls.style.toggleAttribute('data-mixed', !selected);
    if (native) {
        editStyle.disabled = !writable || !nativeStyles.get(id)?.editable;
        editStyle.ariaLabel = editStyle.title = selected ? 'Edit ' + selected.textContent + ' style' : 'Edit style';
    }
    for (const button of styleButtons) {
        const definition = nativeStyles.get(button.dataset.style);
        button.disabled = native ? !applicable || !definition.canApply : !enabled;
        if (native) button.nextElementSibling.disabled = !writable || !definition.editable;
        button.setAttribute('aria-pressed', String(button === selected));
    }
    if (controls.style.disabled) collapseStyleGallery();
    const changed = selected !== currentStyle;
    currentStyle = selected;
    if (changed || !styleGallery.contains(document.activeElement)) setStyleTabStop(styleTabStop());
    if (changed) revealCurrentStyle();
}

controls.color.addEventListener('input', () => {
    controls.color.parentElement.style.setProperty('--text-color', controls.color.value);
});
for (const name of typography) {
    const control = controls[name];
    control.addEventListener('change', () => {
        const value = control.value ? (name === 'size' ? Number(control.value) : control.value) : null;
        const { state } = view;
        formatCommand({ [name]: value })(state, view.dispatch);
        // Resetting a selection of different inherited fonts or sizes changes no marks.
        if (state === view.state) updateToolbar();
    });
}
function updateNativeFormattingTarget(event) {
    if (!view) return;
    const protectedTarget = nativeFormattingTargetIsProtected();
    if (protectedTarget === nativeFormattingTargetProtected &&
        !(event.type === 'focusin' && (protectedStyleBlock || protectedHeadings.has(event.target) ||
            protectedHeadings.has(event.relatedTarget)))) return;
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
controls.editor.addEventListener('requesteditorfocus', event => {
    if (event.target !== view?.dom) return;
    event.preventDefault();
    view.focus();
});
controls.save.addEventListener('click', () => { view.focus(); void session.flush({ explicit: true }); });
controls.retry.addEventListener('click', load);
controls.copy.addEventListener('click', async () => {
    const lines = [];
    const isSuggestion = inlineDraft();
    const tableDraft = objectDraft?.kind === 'text';
    const label = isSuggestion && suggestionLabel();
    if (isSuggestion) lines.push(...suggestedBlocks(view.state.doc).map(block => block.textContent));
    else if (tableDraft) lines.push(objectDraft.rich?.state.doc.textContent ?? cellEdit.input.value);
    else view.state.doc.forEach(block => lines.push(blockText(block)));
    try {
        await navigator.clipboard.writeText(lines.join('\n'));
        const message = isSuggestion ? `Suggested ${label} copied.` : tableDraft ? 'Table draft copied.' : 'Document text copied.';
        showNotice(message + (saveFailure?.conflict ? ' Reload the page to continue editing.' : ''), { copy: true });
    } catch {
        showNotice(tableDraft ? 'Select the table draft and copy it manually.'
            : 'Clipboard access is unavailable. Select the text in the document and copy it manually.', { copy: true });
    }
});
document.addEventListener('keydown', event => {
    if (!view || event.defaultPrevented || event.isComposing ||
        ((objects.dialog.open || paragraphDialog.open || linkDialog.open) && !view.dom.contains(event.target))) return;
    const key = event.key.toLowerCase();
    const shortcut = (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey;
    if (shortcut && key === 's' && session.saveBlock) {
        event.preventDefault();
        void session.flush({ explicit: true });
        return;
    }
    if (objectDraft?.kind === 'text') {
        if (shortcut && key === 's') {
            event.preventDefault();
            void submitObjectEdit();
        }
        return;
    }
    if (!event.target.closest?.('input, textarea, select') &&
        (view.dom.contains(event.target) || !event.target.isContentEditable) && historyShortcut(event)) {
        event.preventDefault();
        return;
    }
    if (key === 'escape' && formatPainter) {
        event.preventDefault();
        setFormatPainter(null);
    } else if (key === 'escape' && inlineDraft() && view.dom.contains(event.target) && !view.composing) {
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
        if (draft || commentDraft && review.panel.contains(event.target)) focusDraft();
        else if (canEdit) void session.flush({ explicit: true });
    } else if (key === 'escape' && !review.panel.hidden && review.panel.contains(event.target)) {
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
        const tool = toolstrip.querySelector(':is(button, select, input):enabled:not([hidden], [hidden] *)');
        if (tool) {
            event.preventDefault();
            tool.focus();
        }
    } else if (event.key === 'Escape' && controls.tools.contains(event.target)) {
        event.preventDefault();
        view.focus();
    }
});
const phoneHeader = window.matchMedia('(max-width: 780px)');
const outlineSummary = controls.outline.querySelector('summary');
const outlineHome = document.createComment('');
controls.outline.before(outlineHome);
let desktopOutlineOpen;

function wordCommandReason(node) {
    if (!node.disabled) return;
    if (!view) return 'Open a document first.';
    if (node === controls.save && session.saveBlock) return session.saveBlock;
    if (node === review.comment && !canReview) return 'You do not have permission to comment.';
    if (objectDraft) return 'Finish the current edit first.';
    if (reviewing || reconciling || saving && node === controls.save) return 'Wait for the document to finish updating.';
    if (writeBlocked()) return 'Resolve the save problem first.';
    if (node === review.mode || node === review.comment) {
        return mode === 'viewing' && canReview ? 'Switch to Editing or Suggesting.' :
            draft ? 'Finish the current review first.' : 'This document is read-only.';
    }
    if (!allowEditing) return savedRevision.trackChanges ? 'Track Changes is on.' : 'This document is read-only.';
    if (mode !== 'editing') return 'Switch to Editing mode.';
    if (node === controls.save) return 'No unsaved changes.';
    if (node === controls.undo || node === controls.redo) return node === controls.undo ? 'Nothing to undo.' : 'Nothing to redo.';
    if (node === authoring.layout) return 'Select an editable table cell.';
    if (node === editStyle) return currentStyle ? 'This style cannot be edited.' : 'Select one style to edit.';
    if (nativeStyles.has(node.dataset.style)) return nativeStyles.get(node.dataset.style).canApply
        ? 'Select editable body paragraphs outside lists and fields.' : 'This style cannot be applied.';
    if (node === references.button || node === references.options) return 'Contents editing is unavailable for this document.';
    if (node === pageSetup.button) return 'Page setup is unavailable for this document.';
    if (node === controls.link || controls.spacing.disabled && controls.tools.contains(node)) return 'Choose editable paragraph text.';
    if (node === controls.pageBreak || node === controls.increaseIndent || node === controls.decreaseIndent) {
        return 'The paragraph layout is locked.';
    }
}

function referenceAction(node, anchor) {
    const kind = anchor.dataset.wordReference;
    const aliases = { entry: 'toc table of contents page number pageref link target',
        caption: 'figure label sequence seq' };
    return {
        id: 'word-edit-' + kind, label: referenceTitles[kind], aliases: aliases[kind], submenu: kind !== 'caption', icon: 'edit',
        run: () => openReference(anchor, node, kind),
    };
}

function wordNavigation(items, origin) {
    if (objectDraft || draft || reviewing || reconciling || view.composing) return;
    const page = byId('browser-page');
    if (!page.disabled && page.getClientRects().length) items.push({
        id: 'word-browser-page', label: 'Go to page', aliases: 'jump page number', icon: 'page', navigate: true,
        run() { page.focus(); page.select(); },
    });
    for (const [index, heading] of headings.entries()) {
        items.push({
            id: 'word-heading-' + heading.key, label: heading.button.textContent, icon: 'heading', navigate: true,
            description: `Heading ${heading.item.dataset.level} · Paragraph ${heading.index + 1}`,
            aliases: `outline section ${index + 1} go to heading`, run: () => heading.button.click(),
        });
    }
    for (const [index, note] of view.dom.querySelectorAll('.word-footnote').entries()) {
        const label = note.getAttribute('aria-label');
        items.push({
            id: 'word-footnote-' + index, label, description: note.textContent, icon: 'note', navigate: true,
            run() {
                if (!view.dom.contains(note)) return;
                protectedPreview(note)?.focus({ preventScroll: true });
                note.scrollIntoView({ block: 'center' });
            },
        });
    }
    if (!references.button.disabled) {
        for (const anchor of view.dom.querySelectorAll('[data-word-reference]')) {
            if (anchor.contains(origin)) continue;
            const node = view.state.doc.nodeAt(view.posAtDOM(anchor, 0, -1));
            const command = referenceAction(node, anchor);
            items.push({ ...command, id: command.id + '-' + node.attrs.key, navigate: true,
                description: anchor.textContent, run() {
                    if (!view.dom.contains(anchor)) return;
                    anchor.scrollIntoView({ block: 'center' });
                    command.run();
                } });
        }
    }
    if (reviewNavigationBusy()) return;
    for (const item of [...reviewLists.all, ...reviewLists.changes]) {
        items.push({
            id: 'word-review-' + (item.kind ?? 'comment') + '-' + item.id,
            label: reviewName(item) + (item.text ? ' · ' + item.text : ''), description: item.author,
            aliases: item.kind ? 'review tracked changes revisions' : 'review notes thread', icon: 'note', navigate: true,
            run() {
                if (reviewNavigationBusy() || !reviewsBySource.get(item.source)?.includes(item)) return;
                openReviewItem(item);
                showReviewLocation(item);
            },
        });
    }
}

document.addEventListener('editorcommands', ({ detail }) => {
    const { items, suggested, origin } = detail;
    detail.reason = wordCommandReason;
    if (!view) return;
    wordNavigation(items, origin);
    for (const [index, button] of styleButtons.entries()) {
        const definition = nativeStyles.get(button.dataset.style);
        if (button === currentStyle || !definition?.editable) continue;
        items.push({
            id: 'word-style-edit-' + index, label: 'Edit ' + definition.name + ' style', aliases: 'modify paragraph style',
            icon: 'edit', submenu: true, navigate: true, disabled: controls.style.disabled,
            reason: wordCommandReason(controls.style), run: () => openStyleEditor(definition),
        });
    }
    const outlineReason = !headings.length ? 'Add a heading to show the outline.' :
        document.body.classList.contains('focused') ? 'Exit focus mode to show the outline.' : undefined;
    items.push({
        id: 'word-outline', label: 'Toggle document outline', aliases: 'headings sidebar navigation pane',
        disabled: Boolean(outlineReason), reason: outlineReason,
        icon: 'heading', run: () => { controls.outline.open = !controls.outline.open; },
    }, {
        id: 'word-paragraph-settings', label: 'Paragraph settings', aliases: 'indentation line spacing page break before',
        icon: 'edit', submenu: true, disabled: controls.spacing.disabled || Boolean(objectDraft),
        reason: wordCommandReason(controls.spacing), run: openParagraphSettings,
    });
    for (const [field, input] of Object.entries(pageOptions)) {
        const available = savedRevision.layout?.page?.[field] != null;
        const kind = field.replace(/Text$/, '');
        const label = field in pageStories ? 'Edit ' + kind : pageOptionLabels[field];
        items.push({
            id: 'word-edit-' + kind, label, aliases: 'page setup insert change ' +
                (field in pageDistances ? 'distance position' : field === 'footerPageNumbering' ? 'numbering total' : 'text'),
            icon: 'page', submenu: true,
            disabled: pageSetup.button.disabled || !available,
            reason: wordCommandReason(pageSetup.button) ?? (available ? undefined : 'This setting cannot be edited here.'),
            run: () => openPageSetup(pageSetup.button, input),
        });
    }

    const reference = origin?.closest('[data-word-reference]');
    if (reference && !references.button.disabled) {
        const node = view.state.doc.nodeAt(view.posAtDOM(reference, 0, -1));
        const command = referenceAction(node, reference);
        items.push(command);
        suggested.push(command.id, references.button, references.options, controls.findToggle);
        return;
    }
    const target = origin?.closest('[data-object-edit]') ?? selectedTableCell?.cell;
    const preview = protectedPreview(target);
    if (preview && canEdit && !writeBlocked() && !objectDraft && !target.closest('[inert]')) {
        const node = view.state.doc.nodeAt(view.posAtDOM(preview, 0, -1));
        const context = objectCommands(node, target, true);
        if (context) {
            const picture = target.dataset.objectEdit === 'picture';
            for (const item of context.items) {
                if (item) items.push({ ...item, icon: picture ? 'edit' : 'table' });
            }
            if (picture) suggested.push('word-picture-properties', 'word-replace-picture', authoring.insertPicture, controls.findToggle);
            else suggested.push('word-edit-cell', authoring.layout, 'word-table-rowAfter', 'word-table-columnAfter',
                'word-paragraph-below-table');
            return;
        }
    }
    if (!canEdit || protectedPreview(origin)) suggested.push(controls.findToggle, 'word-outline', review.toggle, 'print', 'download-copy');
    else if (!view.state.selection.empty) suggested.push(controls.link, review.comment, controls.highlight, controls.clear, controls.findToggle);
    else suggested.push('style-heading1', authoring.insertTable, authoring.insertPicture, controls.pageBreak, review.comment);
});

function layoutWordHeader() {
    const focused = document.activeElement;
    const outlineFocused = controls.outline.contains(focused);
    if (phoneHeader.matches) {
        desktopOutlineOpen = controls.outline.open;
        controls.outline.open = false;
        byId('word-outline-slot').append(controls.outline);
    } else if (desktopOutlineOpen !== undefined) {
        outlineHome.after(controls.outline);
        controls.outline.open = desktopOutlineOpen;
    }

    if (outlineFocused) (controls.outline.open ? focused : outlineSummary).focus({ preventScroll: true });
}

function dismissPhoneOutline(event) {
    if (phoneHeader.matches && controls.outline.open && !controls.outline.contains(event.target)) {
        if (controls.outline.contains(document.activeElement)) outlineSummary.focus({ preventScroll: true });
        controls.outline.open = false;
    }
}

controls.outline.addEventListener('keydown', event => {
    if (!phoneHeader.matches || !controls.outline.open || event.key !== 'Escape' || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    controls.outline.open = false;
    outlineSummary.focus({ preventScroll: true });
});
document.addEventListener('focusin', dismissPhoneOutline);
document.addEventListener('pointerdown', dismissPhoneOutline);
phoneHeader.addEventListener('change', layoutWordHeader);
layoutWordHeader();
const chrome = byId('editor-chrome');
const statusBar = byId('word-status-bar');
function editorScrollInsets() {
    const top = chrome.offsetHeight + 10;
    const bottom = statusBar.offsetHeight + 8 +
        (!review.panel.hidden && getComputedStyle(review.panel).position === 'fixed' ? review.panel.offsetHeight : 0);
    return {
        scrollThreshold: { top, bottom, left: 0, right: 0 },
        scrollMargin: { top, bottom: bottom + 4, left: 5, right: 5 },
    };
}
const editorInsets = new ResizeObserver(() => {
    document.documentElement.style.setProperty('--chrome-height', `${chrome.offsetHeight}px`);
    document.documentElement.style.setProperty('--review-panel-height', `${review.panel.offsetHeight}px`);
    view?.setProps(editorScrollInsets());
    positionCellActions();
});
for (const element of [chrome, statusBar, review.panel]) editorInsets.observe(element);
function updateCellActionHeight() {
    const height = cellEdit.actions.offsetHeight;
    if (height) document.documentElement.style.setProperty('--word-cell-actions-height', `${height}px`);
}
new ResizeObserver(updateCellActionHeight).observe(cellEdit.actions);
new ResizeObserver(() => {
    if (objectDraft?.kind === 'text' && !objectDraft.rich) resizeCellEditor(objectDraft);
}).observe(cellEdit.form);
void load();
