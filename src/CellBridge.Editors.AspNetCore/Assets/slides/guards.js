import { byId, chartDialog, fields, notesField, notesPane, objects, paintTools } from './dom.js';
import { changedDialogFields, chartDraftDirty, paintDraftDirty, pictureDraftDirty, sizeDraft, textLayoutDraft } from './drafts.js';
import { session } from './session.js';
import { canEditPicture } from './shapes.js';
import { drafts, interaction, model, notesDrafts, saveState, selection } from './state.js';

export function canRenameSection(slide) {
    return slide?.canRenameSection === true && !model.deck.slideManagementReadOnly && mayAuthor() &&
        Number.isSafeInteger(slide.slideId) && slide.slideId > 0;
}

export function mayAuthor() {
    return model.canEdit && !model.presenting && !saveState.authoring && !interaction.choosingImage &&
        !saveState.failure?.conflict && !session.recoveryMessage;
}

export function mayMoveSlide() {
    return mayAuthor() && !model.deck.slideManagementReadOnly && model.deck.slides.length > 1;
}

export function slideActionAvailable(kind) {
    if (!mayAuthor() || model.deck.slideManagementReadOnly) return false;
    const count = model.deck.slides.length;
    if (!count) return false;
    if (kind === 'earlier') return model.index > 0;
    if (kind === 'later') return model.index + 1 < count;
    if (kind === 'slideDelete') return count > 1;
    return (kind === 'append' || kind === 'slideDuplicate') && count < 256;
}

export function busy(includeTextSave = true) {
    if (includeTextSave && saveState.savingText || saveState.savingNotes || saveState.authoring ||
        interaction.gesture || interaction.thumbnailDrag || interaction.choosingImage || drafts.section ||
        drafts.cell || drafts.picture || drafts.authoring?.dialog.open || chartDialog.open || paintTools.open ||
        saveState.failure?.conflict || session.recoveryMessage || interaction.composingField || notesField.compositionSlide != null) return true;
    if (sizeDraft() || textLayoutDraft() || drafts.tableSize || interaction.tableDrag || interaction.cornerDrag) return true;
    if (!notesPane.hidden && !notesField.element.hidden && notesField.element.value !==
        (notesDrafts.get(notesField.slide)?.text ?? notesField.baseline ?? '').replace(/\r\n?/g, '\n')) return true;
    for (const [paragraph, field] of fields) {
        // Textareas normalize carriage returns to line feeds.
        if (field.value !== paragraph.text.replace(/\r\n?/g, '\n')) return true;
    }
    return false;
}

export function canOpenSlidePanel() {
    if (drafts.cell) {
        drafts.cell.field.focus({ preventScroll: true });
        return false;
    }
    const panel = document.querySelector('.slide-dialog[open]');
    if (!panel) return true;
    const docked = panel.hasAttribute('data-editor-sidepanel');
    const dirtyDraft = Boolean(
        drafts.authoring?.dialog === panel && (drafts.authoring.saving || changedDialogFields(drafts.authoring.initial)) ||
        panel === paintTools && paintDraftDirty() ||
        panel === chartDialog && (drafts.chart?.saving || chartDraftDirty())
    );
    if (!docked || dirtyDraft) {
        panel.querySelector('input:enabled, select:enabled, textarea:enabled, button:enabled')?.focus({ preventScroll: true });
        return false;
    }
    return true;
}

export function objectCommandBlocked() {
    if (!mayAuthor()) return 'Object editing is currently unavailable.';
    if (interaction.composingField || notesField.compositionSlide != null) return 'Finish entering text, then try again.';
    if (sizeDraft() || drafts.tableSize) return 'Apply or discard the pending size change, then try again.';
    return '';
}

export function pictureAvailable(shape) {
    return canEditPicture(shape) && shape === selection.shape && objects.get(shape)?.isConnected &&
        !objectCommandBlocked() && !model.peerRefreshPending && !session.saveBlock && !drafts.cell;
}

export function pictureCurrent(target) {
    return target.version === model.version && target.slide === model.deck.slides[model.index] && pictureAvailable(target.shape);
}

export function canSavePictureDraft() {
    return pictureDraftDirty() && !byId('picture-apply').disabled && pictureCurrent(drafts.picture);
}
