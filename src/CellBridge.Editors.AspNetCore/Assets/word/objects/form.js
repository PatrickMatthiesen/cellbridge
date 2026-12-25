import { drafts } from '../access.js';
import { objects } from '../controls.js';
import { updateStyleFields } from '../toolbar/style-fields.js';
import { canRemovePicture, updateObjectControls } from './controls.js';
import { closeObjectEdit, submitObjectEdit } from './editor.js';
import { updatePageFields } from './page-fields.js';
import { lockPictureDimensions, updatePictureSize } from './picture-fields.js';
import { objectChanged, objectDraftHasEdits } from './values.js';

export function bindObjectForm() {
    objects.form.addEventListener('input', event => {
        if (!drafts.object || drafts.object.saving) return;
        if (drafts.object.kind === 'style') {
            objects.error.textContent = '';
            updateStyleFields(event.target);
            updateObjectControls();
            return;
        }
        if (drafts.object.kind === 'reference') {
            objects.error.textContent = '';
            updateObjectControls();
            return;
        }
        if (drafts.object.kind === 'pageSetup') {
            objects.error.textContent = '';
            updatePageFields(event.target);
            updateObjectControls();
            return;
        }
        if (drafts.object.authoring) {
            updateObjectControls();
            return;
        }
        if (event.target === objects.name || event.target === objects.alignment) {
            if (!drafts.object.saveFailed && !drafts.object.fileSelected) objects.error.textContent = '';
        } else if (event.target === objects.width || event.target === objects.height) {
            drafts.object.dimension = event.target;
            lockPictureDimensions();
        } else if (event.target === objects.lock) {
            lockPictureDimensions();
        }
        updatePictureSize();
        updateObjectControls();
    });
    objects.form.addEventListener('submit', event => {
        event.preventDefault();
        void submitObjectEdit();
    });
    objects.remove.addEventListener('click', () => {
        if (!drafts.object || !canRemovePicture(drafts.object) || objects.remove.disabled || objectChanged()) return;
        drafts.object.confirmRemove = true;
        updateObjectControls();
        objects.cancel.focus();
    });
    objects.confirmRemove.addEventListener('click', () => {
        void submitObjectEdit({ removePicture: true });
    });
    objects.cancel.addEventListener('click', () => {
        if (drafts.object && !drafts.object.saving) closeObjectEdit();
    });
    objects.dialog.addEventListener('cancel', event => {
        event.preventDefault();
        if (!drafts.object || drafts.object.saving) return;
        if (objectDraftHasEdits()) {
            objects.error.textContent ||= 'Choose Discard changes to close this draft.';
            objects.cancel.focus();
        } else {
            closeObjectEdit(undefined, { focus: !window.CellBridgePanel.redirected(objects.dialog) });
        }
    });
}
