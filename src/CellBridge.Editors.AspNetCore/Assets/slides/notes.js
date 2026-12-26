import { byId, notesField, notesPane, notesToggle, workspace } from './dom.js';
import { session } from './session.js';
import { model, notesDrafts, saveState } from './state.js';

export function createSpeakerNotes({ moveHistory, notifyChange }) {
    let notesOpen = false;

    function updateNotesPane() {
        const slide = model.deck?.slides[model.index];
        const draft = notesDrafts.get(slide?.slideId);
        const notes = slide?.notes;
        notesToggle.disabled = !slide || workspace.inert;
        notesToggle.hidden = model.presenting;
        notesPane.hidden = !notesOpen || !slide || model.presenting;
        notesToggle.setAttribute('aria-expanded', String(!notesPane.hidden));
        if (notesPane.hidden) return;

        const conflict = saveState.failure?.conflict || session.recoveryMessage;
        const readOnly = !model.canEdit || notes?.readOnly;
        const value = draft?.text ?? notes?.text ?? '';
        const resetField = notesField.slide !== slide.slideId ||
            !draft && notesField.baseline !== notes?.text && notesField.element.value !== value;
        const restoreFocus = resetField && document.activeElement === notesField.element;
        if (resetField) {
            // Native textarea undo must stay with the slide and the text it was based on.
            const replacement = notesField.element.cloneNode(false);
            notesField.element.replaceWith(replacement);
            notesField.element = replacement;
        }
        notesField.slide = slide.slideId;
        notesField.baseline = notes?.text;
        notesField.element.hidden = !notes && !draft;
        notesField.element.readOnly = readOnly || !notes || Boolean(conflict || saveState.authoring);
        notesField.element.placeholder = notesField.element.readOnly ? '' : 'Add speaker notes';
        if (notesField.element.value !== value) notesField.element.value = value;
        if (restoreFocus) (notesField.element.hidden ? notesToggle : notesField.element).focus({ preventScroll: true });
        const heading = byId('notes-heading');
        const title = 'Speaker notes for slide ' + (model.index + 1);
        if (heading.textContent !== title) heading.textContent = title;
        const hint = byId('notes-status');
        const message = draft && (conflict || readOnly || !notes) ? 'Copy your unsaved notes before reopening.' :
            !notes || notes.readOnly ? 'Open this slide in PowerPoint to edit its speaker notes.' :
            readOnly ? 'Speaker notes are read-only.' : '';
        if (hint.textContent !== message) hint.textContent = message;
    }

    function toggleNotes() {
        notesOpen = !notesOpen;
        updateNotesPane();
        (notesOpen && !notesField.element.hidden ? notesField.element : notesToggle).focus({ preventScroll: true });
    }

    function trackNotes() {
        const slide = model.deck?.slides[model.index];
        if (notesPane.hidden || notesField.element.readOnly || !slide?.notes ||
            (notesField.compositionSlide != null && notesField.compositionSlide !== slide.slideId)) return;
        const before = slide.notes.text;
        const text = notesField.element.value;
        if (text === before && saveState.savingNotes !== slide.slideId) notesDrafts.delete(slide.slideId);
        else notesDrafts.set(slide.slideId, { before, text, number: model.index + 1 });
        notifyChange();
    }

    notesToggle.addEventListener('click', toggleNotes);
    notesPane.addEventListener('input', event => { if (event.target === notesField.element) trackNotes(); });
    notesPane.addEventListener('compositionstart', event => {
        if (event.target === notesField.element) notesField.compositionSlide = notesField.slide;
    });
    document.addEventListener('compositionend', event => {
        if (event.target.id !== 'notes-text') return;
        if (event.target === notesField.element) trackNotes();
        notesField.compositionSlide = undefined;
    });
    notesPane.addEventListener('keydown', event => {
        if (event.target !== notesField.element) return;
        event.stopPropagation();
        if (event.isComposing || event.altKey) return;
        if (event.key === 'Escape') toggleNotes();
        else if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') session.flush({ explicit: true });
        else if ((event.ctrlKey || event.metaKey) && !notesDrafts.size && !saveState.savingNotes && /^[zy]$/i.test(event.key)) {
            moveHistory(event.key.toLowerCase() === 'y' || event.shiftKey);
        } else return;
        event.preventDefault();
    });

    return { updateNotesPane };
}
