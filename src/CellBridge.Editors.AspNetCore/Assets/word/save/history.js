import { createHistoryQueue } from '../../editor-history.js';
import { history, redo, redoDepth, undo, undoDepth } from '../../word-engine.js';
import { canSuggest, cellWritable, drafts, editing, inlineDraft, writeBlocked } from '../access.js';
import { controls, linkDialog, paragraphDialog } from '../controls.js';
import { model } from '../document/sources.js';
import { sync, view } from '../session.js';

export const editorHistory = history();
const serverUndo = [];
const serverRedo = [];
let excludedRedo = 0;
let queue;

export function resumeHistory(skip) {
    excludedRedo = skip;
}

export function clearServerHistory() {
    serverUndo.length = serverRedo.length = 0;
}

// Each server operation separates two independent ProseMirror histories.
// Only its proof can restore the package. Keep local steps with the exact
// revision they belong to, never apply them across a change in document shape.
export function recordServerChange(data, source) {
    const target = source?.pop();
    if (!source) serverRedo.length = 0;
    if (data.historyReset || !data.history) clearServerHistory();
    if (data.history) {
        const destination = source === serverUndo ? serverRedo : serverUndo;
        const state = view.state;
        // A new server edit branches just like typing after a local Undo.
        const skip = source ? excludedRedo : redoDepth(state);
        const local = !data.historyReset && (undoDepth(state) || redoDepth(state) > skip)
            ? { state: state.reconfigure({ plugins: [editorHistory] }), skip,
                paragraphs: model.revision.paragraphs, mergeScope: model.revision.mergeScope }
            : null;
        destination.push({ restore: data.history, local });
        if (destination.length > 100) destination.shift();
    }
    return data.historyReset ? null : target?.local;
}

function localHistoryDepth(undoing) {
    return undoing ? undoDepth(view.state) : redoDepth(view.state) - (inlineDraft() ? 0 : excludedRedo);
}

function canUseHistory(undoing) {
    if (editing.mode === 'viewing' || editing.reviewing || sync.reconciling || writeBlocked() || model.revision.canWrite === false) return false;
    if (drafts.object?.rich) return cellWritable(drafts.object) &&
        (undoing ? undoDepth : redoDepth)(drafts.object.rich.state) > 0;
    if (inlineDraft()) return canSuggest() && localHistoryDepth(undoing) > 0;
    if (localHistoryDepth(undoing)) return editing.canEdit;
    return Boolean(editing.canReview && !sync.peerRefreshPending && !drafts.review && !drafts.comment && !drafts.object &&
        !paragraphDialog.open && !linkDialog.open && model.revision.history && (undoing ? serverUndo : serverRedo).length);
}

export function updateHistoryButtons() {
    controls.undo.disabled = !queue?.restoring && !canUseHistory(true);
    controls.redo.disabled = !queue?.restoring && !canUseHistory(false);
}

export function recordLocalChange(transaction, previous, state) {
    if (!transaction.getMeta(editorHistory) && transaction.getMeta('addToHistory') !== false) {
        serverRedo.length = 0;
        excludedRedo = 0;
        // If ProseMirror trimmed its oldest events, earlier package
        // restores would also discard the edits it can no longer undo.
        if (undoDepth(state) < undoDepth(previous)) serverUndo.length = 0;
    }
}

export function createHistoryCommand(restoreHistory) {
    queue = createHistoryQueue(undoing => {
        if (!canUseHistory(undoing)) return;
        const editor = drafts.object?.rich ?? view;
        if (editor.composing) return;
        if (drafts.object?.rich || localHistoryDepth(undoing)) (undoing ? undo : redo)(editor.state, editor.dispatch);
        else return () => restoreHistory(undoing ? serverUndo : serverRedo, undoing);
    }, updateHistoryButtons);
    return queue.enqueue;
}
