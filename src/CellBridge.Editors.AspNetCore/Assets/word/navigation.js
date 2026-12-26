import { Selection } from '../word-engine.js';
import { drafts, editing, inlineDraft } from './access.js';
import { cellEdit, controls, linkDialog, objects, paragraphDialog, review, toolstrip } from './controls.js';
import { closeFind, dispatchSearch, openFind, replaceMatches } from './document/search.js';
import { submitObjectEdit } from './objects/editor.js';
import { addComment, cancelSuggestion, clearDraft } from './review/comments.js';
import { focusDraft, panelDraftChanged } from './review/panel.js';
import { changedParagraphFields } from './save/status.js';
import { historyShortcut } from './save/undo.js';
import { session, view } from './session.js';
import { focusCellEditor } from './tables/cells.js';
import { formatPainter, setFormatPainter } from './toolbar/painter.js';
import { confirmParagraphDiscard } from './toolbar/paragraph.js';

export function bindNavigation() {
    // Review text is never an autosave. Intercept Back before the session's
    // navigation handler, and warn on external navigation during a draft or POST.
    document.querySelector('.library-link').addEventListener('click', event => {
        if (paragraphDialog.open && changedParagraphFields.size) {
            event.preventDefault();
            confirmParagraphDiscard();
            return;
        }
        if (!drafts.review && !editing.reviewing && !drafts.object && !drafts.comment) return;
        if (drafts.comment && !panelDraftChanged() && !editing.reviewing) {
            clearDraft(drafts.comment);
            if (!drafts.review && !drafts.object) return;
        }
        event.preventDefault();
        if (drafts.review || drafts.comment && !drafts.object) focusDraft();
        else if (drafts.object?.kind === 'text' && !drafts.object.saving) {
            cellEdit.error.textContent ||= 'Apply or cancel your changes before going back.';
            focusCellEditor();
        }
    }, true);
    controls.editor.addEventListener('mousedown', event => {
        if (!view || event.button !== 0 || event.shiftKey ||
            (event.target !== controls.editor && event.target !== view.dom)) return;
        event.preventDefault();
        const coords = view.posAtCoords({ left: event.clientX, top: event.clientY });
        const doc = view.state.doc;
        const selection = coords ? Selection.near(doc.resolve(coords.pos)) : Selection.atEnd(doc);
        view.dispatch(view.state.tr.setSelection(selection));
        view.focus();
    }, { capture: true });
    controls.editor.addEventListener('requesteditorfocus', event => {
        if (event.target !== view?.dom) return;
        event.preventDefault();
        view.focus();
    });
    document.addEventListener('keydown', event => {
        if (!view || event.defaultPrevented || event.isComposing ||
            ((objects.dialog.open || paragraphDialog.open || linkDialog.open) && !view.dom.contains(event.target))) return;
        const key = event.key.toLowerCase();
        const shortcut = (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey;
        if (shortcut && key === 's' && session.saveBlock) {
            event.preventDefault();
            void session.flush({ explicit: true });
            return;
        }
        if (drafts.object?.kind === 'text') {
            if (shortcut && key === 's') {
                event.preventDefault();
                void submitObjectEdit();
            }
            return;
        }
        if (!event.target.closest?.('input, textarea, select') &&
            (view.dom.contains(event.target) || !event.target.isContentEditable) && historyShortcut(event)) {
            event.preventDefault();
            return;
        }
        if (key === 'escape' && formatPainter) {
            event.preventDefault();
            setFormatPainter(null);
        } else if (key === 'escape' && inlineDraft() && view.dom.contains(event.target) && !view.composing) {
            event.preventDefault();
            cancelSuggestion();
        } else if ((event.ctrlKey || event.metaKey) && event.altKey && key === 'm') {
            event.preventDefault();
            addComment();
        } else if (shortcut && (key === 'f' || key === 'h')) {
            event.preventDefault();
            openFind(key === 'h');
        } else if (shortcut && key === 's') {
            event.preventDefault();
            if (drafts.review || drafts.comment && review.panel.contains(event.target)) focusDraft();
            else if (editing.canEdit) void session.flush({ explicit: true });
        } else if (key === 'escape' && !review.panel.hidden && review.panel.contains(event.target)) {
            event.preventDefault();
            review.close.click();
        } else if (key === 'escape' && (!controls.findPanel.hidden || controls.outline.contains(event.target))) {
            event.preventDefault();
            closeFind();
        } else if (!controls.findPanel.hidden && (key === 'f3' || (key === 'enter' && event.target === controls.findText))) {
            event.preventDefault();
            dispatchSearch({ direction: event.shiftKey ? -1 : 1 });
        } else if (!controls.findPanel.hidden && key === 'enter' && event.target === controls.replaceText) {
            event.preventDefault();
            replaceMatches(false);
        } else if (event.altKey && event.key === 'F10' && controls.editor.contains(event.target)) {
            const tool = toolstrip.querySelector(':is(button, select, input):enabled:not([hidden], [hidden] *)');
            if (tool) {
                event.preventDefault();
                tool.focus();
            }
        } else if (event.key === 'Escape' && controls.tools.contains(event.target)) {
            event.preventDefault();
            view.focus();
        }
    });
}
