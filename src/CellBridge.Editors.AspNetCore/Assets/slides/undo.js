import { createHistoryQueue } from '../editor-history.js';
import { byId, fields } from './dom.js';
import { busy, mayAuthor } from './guards.js';
import { future, history } from './history.js';
import { editableSize } from './paragraphs.js';
import { drafts, interaction, model, notesDrafts, saveState, selection } from './state.js';

let queue;

function canMoveHistory(redo, action = (redo ? future : history).at(-1)) {
    if (!action || !mayAuthor() || saveState.savingNotes || notesDrafts.size || saveState.savingShapeText || drafts.picture) return false;
    if (!redo && saveState.savingText && (action.key === 'fontSize' && !editableSize(action.before) ||
        action === saveState.savingMixedFormatBarrier)) return false;
    return !action.restore || !saveState.savingText && !model.peerRefreshPending && model.historyToken &&
        !(model.deck.slideManagementReadOnly &&
            ['slideMove', 'slideDuplicate', 'slideInsert', 'slideDelete', 'slideLayout', 'renameSection'].includes(action.edit));
}

export function updateHistoryButtons() {
    byId('undo').disabled = !queue?.restoring && !canMoveHistory(false);
    byId('redo').disabled = !queue?.restoring && !canMoveHistory(true);
}

export function createUndo({ notifyChange, runEdit, selectObject, selectSlide, textEditor }) {
    function apply(redo) {
        const stack = redo ? future : history;
        const action = stack.at(-1);
        if (!canMoveHistory(redo, action) || busy(false)) return;
        interaction.typing = null;
        if (action.restore) {
            return () => runEdit({ kind: 'restore' }, { action, redo });
        }
        stack.pop();
        (redo ? history : future).push(action);
        if (model.index !== action.slide) selectSlide(action.slide);
        if (selection.objects.length > 1) selectObject(undefined);
        const field = fields.get(action.paragraph);
        const value = redo ? action.after : action.before;
        if (action.key) {
            textEditor.setFormat(action.paragraph, action.key, value, redo ? action.force : action.wasForced);
        } else {
            field.value = value;
            const textSelectionRange = redo ? action.afterSelection : action.beforeSelection;
            if (textSelectionRange) field.setSelectionRange(...textSelectionRange);
            textEditor.setText(action.paragraph, value);
        }
        field.focus({ preventScroll: true });
        notifyChange();
    }

    queue = createHistoryQueue(apply, updateHistoryButtons);
    for (const [id, redo] of [['undo', false], ['redo', true]]) {
        const button = byId(id);
        button.addEventListener('mousedown', event => { if (event.button === 0) event.preventDefault(); });
        button.addEventListener('click', () => queue.enqueue(redo));
    }

    return { moveHistory: queue.enqueue };
}
