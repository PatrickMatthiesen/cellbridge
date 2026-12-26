import { drafts, editing, editorIsEditable, inlineDraft, inlineReference, updateEditability } from '../access.js';
import { byId, controls, objectMenuId, paragraphDialog, review } from '../controls.js';
import { updateFindControls } from '../document/search.js';
import { updateObjectControls } from '../objects/controls.js';
import { documentDetails } from '../outline.js';
import { updateSaveStatus, warnAboutDraft } from '../save/status.js';
import { sync, view } from '../session.js';
import { updateToolbar } from '../toolbar/toolbar.js';
import { updateReviewCardControls, updateReviewNavigation } from './cards.js';
import { updateCommentButton, updateReviewPanel } from './panel.js';
import { updateDraft } from './suggestions.js';

export function updateReviewControls() {
    const reviewBusy = editing.reviewing || Boolean(drafts.review || drafts.comment);
    const busy = editing.reviewing || sync.reconciling || Boolean(drafts.review || drafts.object);
    if (reviewBusy || drafts.object || paragraphDialog.open) window.addEventListener('beforeunload', warnAboutDraft);
    else window.removeEventListener('beforeunload', warnAboutDraft);
    updateEditability();
    if (!editing.canEdit && byId(objectMenuId)) window.CellBridgeMenu.close();
    document.body.dataset.mode = editing.mode;
    review.mode.value = editing.mode;
    review.mode.disabled = busy || (!editing.canReview && !editing.allowEditing);
    for (const button of review.modes) {
        const mode = button.dataset.wordMode;
        const option = review.mode.querySelector('option[value="' + mode + '"]');
        button.disabled = review.mode.disabled || option.disabled;
        button.setAttribute('aria-pressed', String(editing.mode === mode));
    }
    updateCommentButton(documentDetails?.hasParagraph);
    updateReviewNavigation();
    if (!inlineDraft()) controls.copy.textContent = drafts.object?.kind === 'text' ? 'Copy table draft' : 'Copy document text';
    updateReviewCardControls();
    if (inlineDraft()) updateDraft();
    updateReviewPanel();
    if (!view) return;
    view.setProps({ editable: editorIsEditable });
    updateToolbar();
    updateFindControls();
    if (drafts.object?.kind === 'text' || inlineReference()) updateObjectControls();
    else updateSaveStatus();
}
