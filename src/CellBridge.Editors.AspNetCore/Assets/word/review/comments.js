import { Selection } from '../../word-engine.js';
import { drafts, editing, inlineDraft, writeBlocked } from '../access.js';
import { byId, review, suggestion } from '../controls.js';
import { blockText } from '../document/blocks.js';
import { dispatchSearch, searchKey } from '../document/search.js';
import { refreshedSelection } from '../document/selection.js';
import { model, reviewBlock } from '../document/sources.js';
import { updateDocumentDetails } from '../outline.js';
import { post } from '../save/api.js';
import { dirty } from '../save/changes.js';
import { recordServerChange } from '../save/history.js';
import { showNotice } from '../save/notice.js';
import { replaceSavedDocument, useRevision } from '../save/revision.js';
import { updateSaveLabel } from '../save/status.js';
import { session, sync, view } from '../session.js';
import { currentReviewItem, renderReviews, reviewCards, reviewDecisionPosition, showReviewLocation } from './cards.js';
import { updateReviewControls } from './controls.js';
import {
    commentAnchor, focusDraft, focusReviewForm, panelDraft, panelDraftChanged, showPanel, updateReviewPanel,
} from './panel.js';
import {
    suggestedBlocks, suggestionLabel, suggestionPoint, suggestionRange, suggestionSeparator, suggestionText,
} from './suggestions.js';

function closeReviewPanel() {
    const pending = panelDraft();
    if (pending && !editing.reviewing && !panelDraftChanged()) clearDraft(pending);
    showPanel(false);
    updateReviewPanel();
    review.toggle.focus({ preventScroll: true });
}

export function beginDraft(key, change, item, wholeParagraph) {
    if (editing.reviewing || sync.reconciling || !editing.canReview || editing.mode === 'viewing' || writeBlocked()) return;
    if (drafts.review) return focusDraft();
    const target = reviewBlock(key);
    if (!target) return;
    const original = blockText(target.block);
    const initial = change.kind === 'editInsertion' ? item.text : '';
    const pending = { key, change, initial };
    if (change.kind === 'comment') drafts.comment = { ...pending, anchorText: original, wholeParagraph };
    else drafts.review = pending;
    const labels = {
        editInsertion: 'Edit insertion', reply: 'Reply', comment: 'Add comment',
    };
    byId('review-label').textContent = labels[change.kind];
    review.context.textContent = item ? item.text : original.slice(change.start, change.start + change.length);
    review.context.hidden = !review.context.textContent;
    review.input.value = initial;
    review.form.hidden = false;
    if (!sync.failure) showNotice();
    updateReviewControls();
    focusDraft();
    if (change.kind === 'editInsertion') review.input.select();
}

export function clearDraft(pending = drafts.review) {
    const originalState = pending.originalState;
    const query = originalState && searchKey.getState(view.state).query;
    if (pending === drafts.comment) drafts.comment = null;
    else drafts.review = null;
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

export function addComment() {
    if (review.comment.disabled) return;
    if (drafts.comment) return focusReviewForm();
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
    if ($from.parent.attrs.notes?.length) {
        showNotice('To add a comment, select a paragraph without footnotes or endnotes.');
        return;
    }
    const wholeParagraph = $from.pos === $to.pos;
    const start = wholeParagraph ? 0 : $from.parentOffset;
    const length = wholeParagraph ? $from.parent.content.size : $to.pos - $from.pos;
    beginDraft($from.parent.attrs.key, { kind: 'comment', start, length }, undefined, wholeParagraph);
}

export async function submitReview(key, change, action, endKey) {
    if (editing.reviewing || sync.reconciling || drafts.object || !editing.canReview || editing.mode === 'viewing' || writeBlocked()) return;
    const isComment = change.kind === 'comment';
    if (isComment && (inlineDraft() || view.composing)) return;
    const pending = isComment ? drafts.comment : drafts.review;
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
    editing.reviewing = true;
    updateReviewControls();
    try {
        if (!await session.flush()) return;
        const source = model.sourceByKey.get(key);
        const endSource = endKey === undefined ? undefined : model.sourceByKey.get(endKey);
        const anchor = isComment && commentAnchor();
        if (dirty() || source == null || !reviewBlock(pending?.key ?? key) || !editing.canReview ||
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
            const previousIds = new Set((model.revision.comments ?? []).map(item => item.id));
            newComment = data.comments?.find(item =>
                item.parentId == null && item.source === source && !previousIds.has(item.id));
        }
        const suggestedIndex = inlineDraft() ? drafts.review.index : null;
        if (pending) clearDraft(pending);
        const { selection } = view.state;
        recordServerChange(data);
        useRevision(data, { decision, newComment });
        replaceSavedDocument(data.paragraphs, doc => {
            if (suggestedIndex === null) return refreshedSelection(doc, selection);
            const pos = doc.resolve(0).posAtIndex(Math.min(suggestedIndex, doc.childCount));
            return Selection.near(doc.resolve(pos));
        });
        sync.autosaved = false;
        sync.failure = null;
        sync.recoveryParagraphs = undefined;
        session.setRecoveryNeeded(false);
        showNotice();
        updateDocumentDetails();
        review.status.textContent = isComment ? 'Comment posted.' : 'Review saved.';
        saved = { suggestedIndex };
    } catch (error) {
        const conflict = error.status === 409;
        if (conflict) sync.failure = { conflict: true };
        if (pending) session.setRecoveryNeeded(true);
        const message = error.status === 423 ? 'The document is locked. Close any active Word session and try again.' : error.message;
        const copyMessage = inlineDraft() ? `Copy the suggested ${suggestionLabel()} before reopening.` :
            pending ? 'Copy the review draft from its text field.' : '';
        if (session.recoveryMessage) showNotice(copyMessage);
        else showNotice([message, conflict ? copyMessage : ''].filter(Boolean).join(' '), { copy: inlineDraft() });
    } finally {
        editing.reviewing = false;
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
            const source = model.sourceByKey.get(key);
            const retryCard = card.isConnected ? card : [...reviewCards].find(([item, candidate]) =>
                item.source === source && item.id === change.id && candidate.dataset.kind === card.dataset.kind)?.[1];
            const retry = retryCard?.querySelector(`[data-review-action="${change.kind}"]:enabled`);
            (retry ?? retryCard)?.focus({ preventScroll: true });
        }
    }
}

async function changeMode() {
    const next = review.mode.value;
    review.mode.value = editing.mode;
    if (drafts.review || drafts.object || editing.reviewing || sync.reconciling || editing.mode === next) return;
    if (sync.saving || dirty()) {
        editing.reviewing = true;
        updateReviewControls();
        try {
            if (!await session.flush() || dirty()) return;
        } finally {
            editing.reviewing = false;
            updateReviewControls();
        }
    }
    if ((next === 'editing' && !editing.modeAvailable) || (next === 'suggesting' && !editing.canReview)) return;
    editing.mode = next;
    if (editing.mode === 'viewing') showPanel(false);
    renderReviews();
    updateReviewControls();
    updateDocumentDetails();
    if (!sync.failure) showNotice();
}

export function submitSuggestion() {
    if (!inlineDraft() || view.composing || suggestion.submit.disabled) return;
    const blocks = suggestedBlocks(view.state.doc);
    const text = suggestionText(blocks);
    if (drafts.review.originals.length === 1 && blocks.length === 1) {
        void submitReview(drafts.review.key, { kind: 'suggest', text });
        return;
    }
    const { start, oldEnd, newEnd } = suggestionRange(drafts.review.initial, text);
    const first = suggestionPoint(drafts.review.originals, start);
    const last = suggestionPoint(drafts.review.originals, oldEnd);
    void submitReview(drafts.review.originals[first.index].attrs.key, {
        kind: 'suggest', start: first.offset, end: last.offset,
        replacementParagraphs: text.slice(start, newEnd).split(suggestionSeparator),
    }, undefined, drafts.review.originals[last.index].attrs.key);
}

export function cancelSuggestion() {
    if (!inlineDraft() || editing.reviewing || view.composing) return;
    clearDraft();
    if (!sync.failure && !session.recoveryMessage) showNotice();
    view.focus();
}

export function bindComments() {
    review.mode.addEventListener('change', changeMode);
    for (const button of review.modes) {
        button.addEventListener('click', () => {
            if (button.disabled || review.mode.disabled) return;
            review.mode.value = button.dataset.wordMode;
            review.mode.dispatchEvent(new Event('change', { bubbles: true }));
        });
    }
    review.toggle.addEventListener('click', () => {
        if (!review.panel.hidden) return closeReviewPanel();
        if (panelDraft()) return focusReviewForm();
        showPanel(true);
        byId('review-heading').focus({ preventScroll: true });
    });
    review.close.addEventListener('click', closeReviewPanel);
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
        if (!pending || editing.reviewing) return;
        const action = pending.change.kind;
        const card = reviewCards.get(currentReviewItem);
        clearDraft(pending);
        if (!sync.failure) showNotice();
        const trigger = action === 'comment' ? review.comment
            : card?.querySelector(`[data-review-action="${action}"]:enabled`);
        (trigger?.disabled ? byId('review-heading') : trigger ?? card ?? byId('review-heading')).focus({ preventScroll: true });
    });
    suggestion.submit.addEventListener('click', submitSuggestion);
    suggestion.cancel.addEventListener('click', cancelSuggestion);
}
