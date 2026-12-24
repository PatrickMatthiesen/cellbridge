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

export function useRevision(data, reviewResult) {
    if (byId(objectMenuId)) window.CellBridgeMenu.close();
    model.revision = data;
    const hasContents = data.layout?.blocks?.some(block => block?.reference?.kind === 'entry');
    const contentsAction = hasContents ? 'Update table of contents' : 'Insert table of contents';
    references.button.setAttribute('aria-label', contentsAction);
    references.button.title = contentsAction + ' from headings (TOC)';
    renderStyleGallery(data.layout?.styles ?? []);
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

export function replaceSavedDocument(paragraphs, select, local) {
    const query = searchKey.getState(view.state).query;
    const commentTarget = commentAnchor();
    const previous = view.state.doc;
    const mapping = local && local.mergeScope === model.revision.mergeScope &&
        JSON.stringify(local.paragraphs) === JSON.stringify(paragraphs) && mapSavedSources(local.state.doc, paragraphs);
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
        model.sourceByKey.clear();
        model.sourceRuns.clear();
        model.baseline = makeDocument(paragraphs, model);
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
    sync.peerRefreshPending = false;
    installServerRevision(data);
}

export function installServerRevision(data, local) {
    const { selection } = view.state;
    const protectedSelection = captureProtectedSelection();
    const focused = document.activeElement;
    const scroll = [document.scrollingElement ?? document.documentElement, controls.outline, byId('review-content')]
        .map(element => ({ element, top: element.scrollTop, left: element.scrollLeft }));
    const focusFallback = controls.outlineItems.contains(focused) ? controls.outline.querySelector('summary')
        : view.dom.contains(focused) || controls.tools.contains(focused) ? view.dom : null;

    useRevision(data);
    replaceSavedDocument(data.paragraphs, doc => refreshedSelection(doc, selection, protectedSelection), local);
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
