import { drafts, editing, writeBlocked } from '../access.js';
import { controls, paragraphDialog } from '../controls.js';
import { objectChanged, objectDraftHasEdits } from '../objects/values.js';
import { panelDraftChanged } from '../review/panel.js';
import { session, sync, view } from '../session.js';
import { updateAuthoringToolbar } from '../tables/selection.js';
import { dirty } from './changes.js';
import { setStatus } from './notice.js';

export function updateSaveStatus() {
    const changed = dirty();
    document.body.toggleAttribute('data-word-recovery', Boolean(changed || drafts.review || drafts.comment || drafts.object || sync.uncertainDocument));
    controls.save.disabled = !editing.canEdit || !changed || sync.saving || writeBlocked() || Boolean(session.saveBlock);
    if (view) updateAuthoringToolbar();
    updateSaveLabel(changed);
}

export function updateSaveLabel(changed = dirty()) {
    if (sync.saving || editing.reviewing || drafts.object?.saving) setStatus('saving', 'Saving…');
    else if (writeBlocked()) setStatus('error', 'Reload required');
    else if (session.saveBlock && (editing.allowEditing || editing.canReview || changed)) setStatus('error', 'Save blocked');
    else if (sync.failure) setStatus('error', 'Save failed');
    else if (drafts.review || drafts.comment && panelDraftChanged() || drafts.object && objectDraftHasEdits()) setStatus('dirty', 'Draft');
    else if (changed) setStatus('dirty', 'Unsaved changes');
    else if (editing.mode === 'viewing') setStatus('readonly', editing.allowEditing || editing.canReview ? 'Viewing' : 'Read-only');
    else setStatus('saved', sync.autosaved ? 'Autosaved' : 'Saved');
}

export function warnAboutDraft(event) {
    if (!editing.reviewing && !drafts.review && !(drafts.comment && panelDraftChanged()) &&
        !(drafts.object && (drafts.object.saving || objectChanged())) && !(paragraphDialog.open && changedParagraphFields.size)) return;
    event.preventDefault();
    event.returnValue = 'Unsaved changes';
}

export const changedParagraphFields = new Set();
