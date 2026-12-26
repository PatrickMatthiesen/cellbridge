import { verticalTags } from './document/format.js';

export const objectMenuId = 'word-object-menu';
export const byId = id => document.getElementById(id);

// Selection updates run on every keystroke. Avoid waking ribbon observers for unchanged controls.
export function setControlAttribute(control, name, value) {
    const text = String(value);
    if (control.getAttribute(name) !== text) control.setAttribute(name, text);
}

export const controls = {
    name: byId('document-name'), status: byId('save-status'), save: byId('save'), tools: byId('tools'),
    undo: byId('undo'), redo: byId('redo'), style: byId('word-style-expand'),
    font: byId('font-family'), size: byId('font-size'), color: byId('text-color'),
    grow: byId('word-font-grow'), shrink: byId('word-font-shrink'),
    highlight: byId('text-highlight'), spacing: byId('line-spacing'),
    increaseIndent: byId('increase-indent'), decreaseIndent: byId('decrease-indent'), pageBreak: byId('insert-page-break'),
    painter: byId('format-painter'), painterHint: byId('format-painter-hint'),
    clear: byId('clear-format'), bullet: byId('bullet-list'), ordered: byId('ordered-list'),
    findToggle: byId('find-toggle'), replaceToggle: byId('replace-toggle'),
    findPanel: byId('find-panel'), findText: byId('find-text'),
    replaceText: byId('replace-text'), findPrev: byId('find-prev'), findNext: byId('find-next'),
    replaceOne: byId('replace-one'), replaceAll: byId('replace-all'), findClose: byId('find-close'),
    findMatchCase: byId('find-match-case'), findRegex: byId('find-regex'),
    findCount: byId('find-count'), findMessage: byId('find-message'),
    marks: [...document.querySelectorAll('.tools [data-mark]')],
    scripts: Object.keys(verticalTags).map(byId), link: byId('word-link'),
    alignments: [...document.querySelectorAll('.tools [data-align]')],
    loading: byId('loading-message'), workspace: byId('workspace'), editor: byId('editor'),
    outline: byId('outline'), outlineItems: byId('outline-items'), outlineEmpty: byId('outline-empty'),
    navigation: byId('word-outline'), headingList: byId('word-heading-list'), headingFilter: byId('outline-filter'),
    headingsTab: byId('word-headings'), findTab: byId('word-find'),
    wordCount: byId('word-count'),
    notice: byId('notice'), noticeText: byId('notice-text'), retry: byId('retry'), copy: byId('copy-text'),
};

export const review = {
    mode: byId('review-mode'), toggle: byId('review-toggle'), count: byId('review-count'),
    modes: [...controls.tools.querySelectorAll('[data-word-mode]')],
    previousChange: byId('word-previous-change'), nextChange: byId('word-next-change'),
    accept: byId('word-accept-change'), reject: byId('word-reject-change'),
    panel: byId('review-panel'), close: byId('review-close'), items: byId('review-items'),
    navigation: byId('review-navigation'), filter: byId('review-filter'), summary: byId('review-summary'),
    emptyHelp: byId('review-empty-help'),
    draftNote: byId('review-draft-note'),
    context: byId('review-context'),
    previous: byId('review-previous'), next: byId('review-next'), position: byId('review-position'),
    comment: byId('add-comment'), form: byId('review-form'), input: byId('review-text'),
    submit: byId('review-submit'), cancel: byId('review-cancel'), status: byId('review-status'),
};

export const toolstrip = controls.tools.querySelector('.editor-toolstrip');
export const suggestion = {
    actions: byId('suggest-actions'), submit: byId('suggest-submit'), cancel: byId('suggest-cancel'),
};

export const objects = {
    dialog: byId('object-dialog'), form: byId('object-form'), title: byId('object-title'),
    pictureFields: byId('object-picture-fields'),
    name: byId('object-name'), alignment: byId('object-alignment'),
    remove: byId('word-picture-remove'), question: byId('word-picture-question'), confirmRemove: byId('word-picture-confirm'),
    width: byId('object-width'), height: byId('object-height'), lock: byId('object-lock'), alt: byId('object-alt'),
    error: byId('object-error'), progress: byId('object-progress'), status: byId('object-edit-status'),
    apply: byId('object-apply'), cancel: byId('object-cancel'),
};

export const pageSetup = {
    button: byId('word-page-setup'), fields: byId('word-page-fields'),
    commands: [...toolstrip.querySelectorAll('[data-page-field]')],
    storyStatus: byId('word-story-status'),
    size: byId('word-page-size'), orientation: byId('word-page-orientation'), margins: byId('word-page-margins'),
};

export const references = {
    options: byId('word-contents-options'),
    button: byId('word-contents'), fields: byId('word-reference-fields'), help: byId('word-reference-help'),
    label: byId('word-reference-label'), text: byId('word-reference-text'), entry: byId('word-reference-entry'),
    target: byId('word-reference-target'), page: byId('word-reference-page'), sync: byId('word-reference-sync'),
    manage: byId('word-reference-manage'), manager: byId('word-contents-manager'), rows: byId('word-contents-rows'),
    refresh: byId('word-contents-refresh'), pages: byId('word-contents-pages'), heading: byId('word-contents-heading'),
    append: byId('word-contents-append'), summary: byId('word-contents-summary'),
};

export const noteEdit = {
    button: byId('word-note'), editor: byId('word-note-edit'), label: byId('word-note-label'), text: byId('word-note-text'),
    error: byId('word-note-error'), apply: byId('word-note-apply'), cancel: byId('word-note-cancel'), remove: byId('word-note-delete'),
};

export const captionEdit = {
    editor: byId('word-caption-edit'), prefix: byId('word-caption-prefix'), text: byId('word-caption-text'),
    number: byId('word-caption-number'), error: byId('word-caption-error'),
};

export const pageFields = ['width', 'height', 'top', 'right', 'bottom', 'left'];
export const pageInputs = Object.fromEntries(pageFields.map(field => [field, byId('word-page-' + field)]));
export const pageStories = { headerText: byId('word-page-header'), footerText: byId('word-page-footer') };
export const pageDistances = { headerDistance: byId('word-page-header-distance'), footerDistance: byId('word-page-footer-distance') };
export const pageOptions = {
    columns: byId('word-page-columns'), columnGap: byId('word-page-column-gap'),
    ...pageStories, ...pageDistances,
    differentFirstPage: byId('word-page-different-first'), footerPageNumbering: byId('word-page-footer-numbering'),
};

export const cellEdit = {
    form: byId('word-cell-edit'), input: byId('word-cell-text'), actions: byId('word-cell-actions'),
    apply: byId('word-cell-apply'), cancel: byId('word-cell-cancel'),
    error: byId('word-cell-error'), progress: byId('word-cell-progress'), layout: byId('word-cell-edit-layout'),
};
export const cellLabel = cellEdit.input.getAttribute('aria-label');
export const authoring = {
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

export const tableActions = new Map(Array.from(authoring.palette.querySelectorAll('[data-table-action]'),
    button => [button.dataset.tableAction, button]));
export const cellMargins = Object.fromEntries(['top', 'bottom', 'left', 'right'].map(side =>
    [side, byId('word-table-margin-' + side)]));

export function element(tag, text, className) {
    const node = document.createElement(tag);
    node.textContent = text;
    if (className) node.className = className;
    return node;
}

export const linkDialog = byId('link-dialog');
export const paragraphDialog = byId('paragraph-dialog');
export const editStyle = byId('word-style-edit');
export const styleFields = byId('word-style-fields');
export const chrome = byId('editor-chrome');
export const statusBar = byId('word-status-bar');
