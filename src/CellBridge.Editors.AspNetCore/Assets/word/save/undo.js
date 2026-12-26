import { editing, editorIsEditable, writeBlocked } from '../access.js';
import { controls, review } from '../controls.js';
import { model } from '../document/sources.js';
import { updateReviewControls } from '../review/controls.js';
import { session, sync, view } from '../session.js';
import { clearTableCell } from '../tables/selection.js';
import { post } from './api.js';
import { dirty } from './changes.js';
import { clearServerHistory, createHistoryCommand, recordServerChange } from './history.js';
import { showNotice } from './notice.js';
import { installServerRevision } from './revision.js';

export const applyHistory = createHistoryCommand(restoreHistory);

async function restoreHistory(source, undoing) {
    const target = source.at(-1);
    const focused = document.activeElement;
    const returnToEditor = view.dom.contains(focused) || focused === controls.undo || focused === controls.redo;
    editing.reviewing = true;
    updateReviewControls();
    try {
        // An undo of saved typing is itself a pending paragraph save. Finish
        // it first so the reverse proof includes precisely those changes.
        if (!await session.flush() || dirty() || writeBlocked() || sync.peerRefreshPending ||
            source.at(-1) !== target || !editing.canReview || model.revision.canWrite === false || !model.revision.history) return;
        const data = await post(session, { restore: target.restore });
        const local = recordServerChange(data, source);
        clearTableCell();
        installServerRevision(data, local, { preserveUnchangedBody: true });
        review.status.textContent = undoing ? 'Change undone.' : 'Change redone.';
        return true;
    } catch (error) {
        if (error.status === 409) {
            sync.failure = { conflict: true };
            clearServerHistory();
        } else if (error.status === 410 || error.status === 422) source.length = 0;
        showNotice(session.recoveryMessage ? '' : error.message);
    } finally {
        editing.reviewing = false;
        updateReviewControls();
        // A restored document can remove the focused cell or protected block.
        if (returnToEditor && document.activeElement === document.body && editorIsEditable()) view.focus();
    }
}

export function historyShortcut(event) {
    if (!(event.ctrlKey || event.metaKey) || event.altKey || event.isComposing || view.composing) return false;
    const key = event.key.toLowerCase();
    if (key !== 'z' && (key !== 'y' || event.shiftKey)) return false;
    applyHistory(key === 'z' && !event.shiftKey);
    return true;
}
