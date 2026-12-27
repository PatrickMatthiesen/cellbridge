import { closeHistory, EditorState } from '../../word-engine.js';
import { setPageSize } from '../../word-layout.js';
import { drafts, editing, updatePermissions } from '../access.js';
import { byId, controls, objectMenuId, pageSetup, references, review } from '../controls.js';
import { blockText } from '../document/blocks.js';
import { dispatchSearch, searchKey } from '../document/search.js';
import {
    captureProtectedSelection, previewTextPosition, refreshedProtectedPreview, refreshedSelection,
} from '../document/selection.js';
import { makeDocument, mapSavedSources } from '../document/serialization.js';
import { installSources, model } from '../document/sources.js';
import { pageSetupAvailable, pageStoryTarget } from '../objects/page-fields.js';
import { updateDocumentDetails } from '../outline.js';
import { renderReviews } from '../review/cards.js';
import { updateReviewControls } from '../review/controls.js';
import { commentAnchor } from '../review/panel.js';
import { session, sync, view } from '../session.js';
import { renderStyleGallery } from '../toolbar/style-gallery.js';
import { clearServerHistory, resumeHistory } from './history.js';
import { showNotice } from './notice.js';

const projectedBaselines = new WeakMap();

// These are server JSON values. Compare strings in place, including the
// media in nested tables, without constructing two serialized documents.
function sameProjection(before, after) {
    if (before === after) return true;
    if (!before || !after || typeof before !== 'object' || typeof after !== 'object') return false;
    if (Array.isArray(before)) return Array.isArray(after) && before.length === after.length &&
        before.every((value, index) => sameProjection(value, after[index]));
    if (Array.isArray(after)) return false;
    const keys = Object.keys(before);
    return keys.length === Object.keys(after).length &&
        keys.every(key => Object.hasOwn(after, key) && sameProjection(before[key], after[key]));
}

export function rebuildSavedBaseline(paragraphs) {
    model.sourceByKey.clear();
    model.sourceRuns.clear();
    model.baseline = makeDocument(paragraphs, model);
    projectedBaselines.set(model.revision, model.baseline);
}

function canReuseBaseline(data) {
    const { baseline, revision } = model;
    // A paragraph save can leave a baseline assembled from local edits.
    // Reuse only a clean body projected from the current server revision.
    return view.state.doc === baseline && projectedBaselines.get(revision) === baseline &&
        !data.historyReset && data.mergeScope === revision.mergeScope &&
        sameProjection(revision.paragraphs, data.paragraphs) &&
        sameProjection(revision.layout?.blocks, data.layout?.blocks) &&
        sameProjection(revision.layout?.styles, data.layout?.styles) &&
        ['canEdit', 'canWrite', 'canReview', 'trackChanges'].every(key => revision[key] === data[key]) &&
        ['revisions', 'comments'].every(key => sameProjection(revision[key], data[key]));
}

export function useRevision(data, reviewResult) {
    if (byId(objectMenuId)) window.CellBridgeMenu.close();
    model.revision = data;
    const hasContents = data.layout?.blocks?.some(block => block?.reference?.kind === 'entry');
    const contentsAction = hasContents ? 'Update table of contents' : 'Insert table of contents';
    references.button.setAttribute('aria-label', contentsAction);
    references.button.title = contentsAction + ' from headings (TOC)';
    renderStyleGallery(data.layout?.styles ?? [], data.layout?.useBasicStyles);
    setPageSize(data.layout?.page);
    const page = data.layout?.page;
    const availableOptions = ['Page size', 'orientation', 'margins'];
    if (page?.columns) availableOptions.push('columns');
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
    updatePermissions(data);
    review.mode.options[0].disabled = !editing.modeAvailable;
    review.mode.options[1].disabled = !editing.canReview;
    review.mode.title = data.trackChanges ? 'Track Changes is on. Submit edits as suggestions.' : 'Document mode';
    review.mode.parentElement.hidden = false;
    review.toggle.hidden = false;
    model.reviewsBySource = new Map();
    for (const item of [...(data.revisions ?? []), ...(data.comments ?? [])]) {
        if (!model.reviewsBySource.has(item.source)) model.reviewsBySource.set(item.source, []);
        model.reviewsBySource.get(item.source).push(item);
    }
    renderReviews(reviewResult);
    controls.name.textContent = data.name;
    controls.name.title = data.name;
    document.title = `${data.name} · CellBridge`;
}

export function replaceSavedDocument(paragraphs, select, local, reuseBaseline) {
    const query = searchKey.getState(view.state).query;
    const commentTarget = commentAnchor();
    const previous = view.state.doc;
    const mapping = local && local.mergeScope === model.revision.mergeScope &&
        sameProjection(local.paragraphs, paragraphs) && mapSavedSources(local.state.doc, paragraphs);
    const { plugins } = view.state;
    if (mapping) {
        installSources(mapping);
        model.baseline = local.state.doc;
        resumeHistory(local.skip);
        const state = local.state.reconfigure({ plugins });
        view.updateState(state.apply(closeHistory(state.tr)));
    } else {
        if (local) clearServerHistory();
        resumeHistory(0);
        if (reuseBaseline) projectedBaselines.set(model.revision, model.baseline);
        else rebuildSavedBaseline(paragraphs);
        view.updateState(EditorState.create({ doc: model.baseline, plugins, selection: select?.(model.baseline) }));
    }
    if (drafts.comment) {
        // A whole-document refresh replaces keys. Carry the anchor forward only
        // when the same paragraph can be identified unambiguously.
        const matches = (doc, text) => doc.children.filter(block => blockText(block) === text);
        const text = commentTarget && blockText(commentTarget.block);
        const candidates = commentTarget && matches(previous, text).length === 1 ? matches(model.baseline, text) : [];
        drafts.comment.key = candidates.length === 1 && candidates[0].isTextblock ? candidates[0].attrs.key : null;
    }
    if (query) dispatchSearch({ query }, false);
}

export function installPeerRevision(data) {
    clearServerHistory();
    installServerRevision(data);
}

export function installServerRevision(data, local, { preserveUnchangedBody = false } = {}) {
    const { selection } = view.state;
    const protectedSelection = captureProtectedSelection();
    const focused = document.activeElement;
    const scroll = [document.scrollingElement ?? document.documentElement, controls.outline, byId('review-content')]
        .map(element => ({ element, top: element.scrollTop, left: element.scrollLeft }));
    const fromOutline = controls.outlineItems.contains(focused);
    const fromEditor = view.dom.contains(focused) || controls.tools.contains(focused);

    const reuseBaseline = preserveUnchangedBody && !local && canReuseBaseline(data);
    useRevision(data);
    replaceSavedDocument(data.paragraphs, doc => refreshedSelection(doc, selection, protectedSelection), local, reuseBaseline);
    sync.autosaved = false;
    sync.failure = null;
    sync.recoveryParagraphs = undefined;
    session.setRecoveryNeeded(false);
    showNotice();
    updateDocumentDetails();
    updateReviewControls();
    const preview = refreshedProtectedPreview(protectedSelection);
    if (preview?.tabIndex >= 0 && (focused === protectedSelection.dom || focused === view.dom)) {
        preview.focus({ preventScroll: true });
    } else if (document.activeElement !== focused && (fromOutline || fromEditor)) {
        // A replaced heading must not send the next Undo to the filter input.
        const target = fromOutline && focused.isConnected && !focused.parentElement.hidden ? focused : view.dom;
        target.focus({ preventScroll: true });
    }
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
