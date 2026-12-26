import { byId, fields, notesField, objects, tableEditCell, tableTools } from './dom.js';
import { sizeDraft } from './drafts.js';
import { layoutFrame } from './drawing.js';
import { updateFormatControls } from './formatting.js';
import { selectionBounds } from './geometry.js';
import { busy, mayAuthor } from './guards.js';
import { recoveryCommand } from './recovery.js';
import { session } from './session.js';
import { insertion } from './shapes.js';
import { drafts, interaction, model, saveState, selection, textDirty } from './state.js';
import { showError } from './status.js';

export function createAuthoringController({ gestures, updateControls }) {
    async function runEdit(command, replay, dragged) {
        if (!mayAuthor(command) || interaction.composingField || notesField.compositionSlide != null || sizeDraft() ||
            drafts.cell && !drafts.cell.saving || command.kind === 'moveObjects' && saveState.savingText) return false;
        // Release pointer capture while leaving a dropped object at its preview bounds until saving settles.
        gestures.cancelGesture(!dragged);
        const initiator = document.activeElement;
        const job = { edit: { slide: model.index, ...command }, replay, dragged,
            canQueueHistory: !replay && !busy(false),
            copyVersion: command.kind === 'copyObject' && command.target != null ? model.version : undefined,
            focusHandle: selection.frame?.contains(initiator) ? initiator.dataset.handle : undefined };
        const { edit } = job;
        const originalSlide = model.deck.slides[edit.slide];
        saveState.authoring = job;
        interaction.typing = null;
        for (const field of fields.values()) field.readOnly = true;
        updateFormatControls();
        updateControls();
        session.changed();
        try {
            await session.flush({ explicit: true });
            if (job.completed) {
                saveState.recoveryAuthoring = undefined;
                session.setRecoveryNeeded(false);
            } else if (!job.staleCopy && !replay) {
                saveState.recoveryAuthoring = recoveryCommand(edit, originalSlide);
                session.setRecoveryNeeded(true, drafts.authoring?.dialog ?? initiator.closest('dialog'));
            }
            if (!job.completed && !job.staleCopy && byId('notice').hidden && !session.recoveryMessage && !session.saveBlock) {
                showError('The command was not saved. Check the connection and save any pending text before trying again.', false);
            }
            return Boolean(job.completed);
        } finally {
            saveState.authoring = undefined;
            if (dragged?.every(shape => objects.has(shape))) {
                dragged.forEach(shape => gestures.previewBounds(shape));
                if (selection.frame) layoutFrame(selection.shape ?? selectionBounds(selection.objects));
            }
            for (const field of fields.values()) field.readOnly = selection.objects.length > 1;
            updateFormatControls();
            updateControls();
            // The new object is visibly selected. Give it keyboard focus too, unless the
            // user has already moved on while saving or a panel still owns focus.
            if (job.completed && !replay && (insertion.includes(command.kind) || command.kind === 'replaceImage') && !drafts.authoring &&
                (document.activeElement === document.body || document.activeElement === initiator)) {
                objects.get(selection.shape)?.focus({ preventScroll: true });
            }
            if (document.activeElement === document.body) {
                const handle = job.focusHandle && selection.frame?.querySelector(`[data-handle="${job.focusHandle}"]:enabled`);
                const focus = handle || (initiator.matches(':enabled') ? initiator :
                    !tableTools.hidden && tableTools.contains(initiator) && !tableEditCell.disabled ? tableEditCell : null);
                focus?.focus({ preventScroll: true });
            }
            if (!textDirty()) session.changed();
            job.releaseHistory?.();
        }
    }

    return { runEdit };
}
