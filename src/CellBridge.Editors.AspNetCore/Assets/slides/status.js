import { byId } from './dom.js';
import {
    cellDraftDirty, changedDialogFields, chartDraftDirty, paintDraftDirty, pictureDraftDirty, sizeDraft,
    textLayoutDraft,
} from './drafts.js';
import { canSavePictureDraft } from './guards.js';
import { session } from './session.js';
import { dirty, drafts, model, saveState } from './state.js';

const status = byId('save-status');

const objectCommandStatus = byId('object-command-status');

export function setStatus(state, message) {
    status.dataset.state = state;
    if (status.textContent !== message) status.textContent = message;
}

export function updateSaveStatus() {
    byId('save').disabled = !model.canEdit || !(dirty() || cellDraftDirty() || canSavePictureDraft()) ||
        saveState.savingText || !!saveState.savingNotes || !!saveState.authoring || !!saveState.failure?.conflict ||
        Boolean(session.recoveryMessage || session.saveBlock);
    if (saveState.savingText || saveState.savingNotes || saveState.authoring) setStatus('saving', 'Saving…');
    else if (session.recoveryMessage || saveState.failure?.conflict) setStatus('error', 'Reload required');
    else if (session.saveBlock && (model.canEdit || dirty())) setStatus('error', 'Save blocked');
    else if (saveState.failure) setStatus('error', 'Save failed');
    else if (!model.canEdit) setStatus('readonly', 'Read-only');
    else if (dirty()) setStatus('dirty', 'Unsaved changes');
    else if (session.draftDirty) setStatus('dirty', 'Draft');
    else setStatus('saved', saveState.autosaved ? 'Autosaved' : 'Saved');
}

export function updateDraftWarning() {
    const hadDraft = session.draftDirty;
    session.setDraftDirty(sizeDraft() || textLayoutDraft() || cellDraftDirty() || pictureDraftDirty() ||
        chartDraftDirty() || paintDraftDirty() || Boolean(drafts.tableSize) ||
        Boolean(drafts.section && drafts.section.field.value !== drafts.section.initial) ||
        Boolean(drafts.authoring?.dialog.open && changedDialogFields(drafts.authoring.initial)));
    if (model.deck && (drafts.cell || hadDraft !== session.draftDirty)) updateSaveStatus();
}

export function showError(message, retry) {
    byId('message').textContent = message;
    byId('retry').hidden = !retry;
    byId('notice').hidden = false;
}

export function objectMessage(message, error = false) {
    objectCommandStatus.toggleAttribute('data-error', error);
    objectCommandStatus.textContent = message;
}
