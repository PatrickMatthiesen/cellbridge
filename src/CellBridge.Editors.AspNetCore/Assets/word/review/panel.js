import { drafts, editing, inlineDraft, reviewNavigationBusy, writeBlocked } from '../access.js';
import { review } from '../controls.js';
import { blockText } from '../document/blocks.js';
import { reviewBlock } from '../document/sources.js';
import { view } from '../session.js';

export function showPanel(open) {
    if (open) {
        if (window.CellBridgeSidePanel && !window.CellBridgeSidePanel.claimSlot('word-review', {
            onClose: () => showPanel(false),
        })) return;
    } else {
        window.CellBridgeSidePanel?.releaseSlot('word-review');
    }
    review.panel.hidden = !open;
    review.toggle.setAttribute('aria-expanded', String(open));
}

export function panelDraft() {
    return drafts.comment ?? (inlineDraft() ? undefined : drafts.review);
}

export function panelDraftChanged() {
    const pending = panelDraft();
    return Boolean(pending && review.input.value !== pending.initial);
}

export function commentAnchor() {
    if (!drafts.comment) return;
    const target = reviewBlock(drafts.comment.key, inlineDraft() ? drafts.review.originalState.doc : view.state.doc);
    if (!target?.block.isTextblock || target.block.attrs.notes?.length) return;
    const { change, anchorText, wholeParagraph } = drafts.comment;
    const text = blockText(target.block);
    if (wholeParagraph) return { ...target, start: 0, length: text.length };
    if (text === anchorText) return { ...target, start: change.start, length: change.length };
    const quote = anchorText.slice(change.start, change.start + change.length);
    const start = text.indexOf(quote);
    if (start >= 0 && text.lastIndexOf(quote) === start && anchorText.indexOf(quote) === anchorText.lastIndexOf(quote)) {
        return { ...target, start, length: change.length };
    }
}

export function updateReviewPanel() {
    const pending = panelDraft();
    const changed = panelDraftChanged();
    const writable = editing.canReview && editing.mode !== 'viewing';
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
    const message = !drafts.comment ? '' : inlineDraft() ? 'Submit or cancel the suggestion before sending this comment.'
        : !anchor ? 'The comment anchor changed. Copy your draft to a new comment.' : '';
    if (anchor && drafts.comment.wholeParagraph) {
        const text = blockText(anchor.block);
        if (review.context.textContent !== text) review.context.textContent = text;
        review.context.hidden = !text;
    }
    if (review.draftNote.textContent !== message) review.draftNote.textContent = message;
    review.draftNote.hidden = !message;
    review.input.readOnly = editing.reviewing || !writable;
    review.cancel.disabled = editing.reviewing;
    review.submit.disabled = editing.reviewing || !writable || writeBlocked() || Boolean(message || drafts.object) ||
        !changed || (['comment', 'reply'].includes(change.kind) && !value.trim());
}

export function focusDraft() {
    if (inlineDraft()) view.focus();
    else focusReviewForm();
}

export function focusReviewForm() {
    showPanel(true);
    updateReviewPanel();
    review.input.focus();
    review.form.scrollIntoView?.({ block: 'nearest' });
}

export function updateCommentButton(hasParagraph) {
    review.comment.disabled = !editing.canReview || editing.mode === 'viewing' || editing.reviewing ||
        (drafts.comment ? Boolean(drafts.object) : !hasParagraph || reviewNavigationBusy() || writeBlocked());
    review.comment.setAttribute('aria-label', drafts.comment ? 'Resume comment draft' : 'Add comment');
}
