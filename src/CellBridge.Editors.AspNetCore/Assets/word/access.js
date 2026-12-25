import { model } from './document/sources.js';
import { session, sync } from './session.js';

export const editing = {
    mode: undefined,
    allowEditing: false,
    modeAvailable: false,
    canEdit: false,
    canReview: false,
    reviewing: false,
};

export const drafts = { review: undefined, comment: undefined, object: undefined };

export function writeBlocked() {
    return Boolean(session.recoveryMessage || sync.failure?.conflict);
}

export function reviewNavigationBusy() {
    return editing.reviewing || sync.reconciling || Boolean(drafts.review || drafts.object || drafts.comment && editing.mode !== 'viewing');
}

export function inlineDraft() {
    return drafts.review?.change.kind === 'suggest';
}

export function inlineReference() {
    return drafts.object?.action === 'caption' || drafts.object?.action === 'note';
}

export function canSuggest() {
    return editing.mode === 'suggesting' && editing.canReview && !editing.reviewing && !sync.reconciling && !drafts.object && !writeBlocked() &&
        (!drafts.review || inlineDraft());
}

export function editorIsEditable() {
    return editing.canEdit || canSuggest();
}

export function objectEditsAvailable() {
    return editing.mode === 'editing' && editing.allowEditing && model.revision.canWrite !== false && !writeBlocked();
}

export function cellWritable(pending) {
    return pending === drafts.object && !pending.saving && !pending.stale && objectEditsAvailable();
}

export function updatePermissions(data) {
    editing.allowEditing = data.canEdit && !data.trackChanges;
    editing.canReview = data.canReview ?? data.canEdit;
    // Commented paragraphs are protected. Keep Editing available when a comment
    // protects the last editable paragraph, with document changes still gated by canEdit.
    editing.modeAvailable = editing.allowEditing || (editing.modeAvailable && editing.canReview && !data.trackChanges &&
        data.comments?.length > 0 && data.paragraphs.every(paragraph => paragraph.readOnly));
    if (!editing.mode || (editing.mode === 'editing' && !editing.modeAvailable) || (editing.mode === 'suggesting' && !editing.canReview)) {
        editing.mode = editing.modeAvailable ? 'editing' : editing.canReview ? 'suggesting' : 'viewing';
    }
}

export function updateEditability() {
    // Keep body text editable while a panel holds a draft. Freeze it while
    // installing an object edit, which replaces the entire document.
    editing.canEdit = editing.allowEditing && editing.mode === 'editing' && !editing.reviewing && !sync.reconciling && !drafts.review &&
        drafts.object?.kind !== 'text' && !inlineReference() && !drafts.object?.saving;
}
