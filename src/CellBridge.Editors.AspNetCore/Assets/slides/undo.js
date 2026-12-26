import { createHistoryQueue } from '../editor-history.js';
import { byId, fields } from './dom.js';
import { busy, mayAuthor } from './guards.js';
import { future, history } from './history.js';
import { editableSize } from './paragraphs.js';
import { drafts, interaction, model, notesDrafts, saveState, selection } from './state.js';

let queue;

function canQueueHistory() {
    return (queue?.restoring || saveState.authoring?.canQueueHistory) &&
        model.canEdit && !model.presenting && !model.peerRefreshPending && !document.querySelector('dialog[open]');
}

function canMoveHistory(redo, action = (redo ? future : history).at(-1)) {
    if (!action || !mayAuthor() || saveState.savingNotes || notesDrafts.size || saveState.savingShapeText || drafts.picture) return false;
    if (!redo && saveState.savingText && (action.key === 'fontSize' && !editableSize(action.before) ||
        action === saveState.savingMixedFormatBarrier)) return false;
    return !action.restore || !saveState.savingText && !model.peerRefreshPending && model.historyToken &&
        !(model.deck.slideManagementReadOnly &&
            ['slideMove', 'slideDuplicate', 'slideInsert', 'slideDelete', 'slideLayout', 'renameSection'].includes(action.edit));
}

export function updateHistoryButtons() {
    const queued = canQueueHistory();
    byId('undo').disabled = !queued && !canMoveHistory(false);
    byId('redo').disabled = !queued && !canMoveHistory(true);
}

export function createUndo({ notifyChange, runEdit, selectObject, selectSlide, textEditor }) {
    function apply(redo) {
        const stack = redo ? future : history;
        const action = stack.at(-1);
        if (!canMoveHistory(redo, action) || busy(false) || document.querySelector('dialog[open]')) return;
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
    function moveHistory(redo) {
        const job = saveState.authoring;
        if ((job || queue.restoring) && !canQueueHistory()) return;
        if (!job || job.replay) {
            queue.enqueue(redo);
            return;
        }
        queue.enqueue(redo, () => new Promise(resolve => {
            // Wait through flush and cleanup, then require this edit's own entry.
            job.releaseHistory = () => resolve(job.completed && job.historyAction &&
                history.at(-1) === job.historyAction && model.historyToken === job.historyAction.restore);
        }));
    }

    for (const [id, redo] of [['undo', false], ['redo', true]]) {
        const button = byId(id);
        button.addEventListener('mousedown', event => { if (event.button === 0) event.preventDefault(); });
        button.addEventListener('click', () => moveHistory(redo));
    }

    return { moveHistory };
}
