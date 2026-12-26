import { createHistoryQueue } from '../editor-history.js';
import { canUseHistory, historyBlocked, submittedUndoCell, worksheetDialogOpen } from './actions.js';
import { parseAddress } from './addresses.js';
import { applyChanges, trackHistoryChange } from './cells.js';
import { updateControls } from './controls.js';
import { editChanged, setNotice, updateNotice } from './draft.js';
import { grid, inspector, redoButton, undoButton } from './elements.js';
import { applyEntryDifference, entryAt } from './entries.js';
import { clearFilter } from './filter.js';
import { finishEdit } from './formulas.js';
import { nameCommands } from './names.js';
import { changeDimensions } from './resize.js';
import { session } from './session.js';
import { switchSheet } from './sheets.js';
import { cursor, model, redo, undo } from './state.js';
import { runStructure } from './structure-save.js';

const queue = createHistoryQueue(moveHistory, () => {
    const focused = document.activeElement;
    updateHistoryButtons();
    if ((focused === undoButton || focused === redoButton) && focused.disabled && !grid.hidden)
        grid.focus({ preventScroll: true });
});

export const applyHistory = queue.enqueue;

export function updateHistoryButtons() {
    const last = undo.at(-1);
    const next = redo.at(-1);
    undoButton.disabled = !queue.restoring && (!inspector.hidden || !canUseHistory(last) ||
        (!editChanged() && (historyBlocked(last) || Boolean(submittedUndoCell(last)))));
    redoButton.disabled = !queue.restoring && (!inspector.hidden || !canUseHistory(next) || historyBlocked(next));
}

function moveHistory(undoing) {
    const source = undoing ? undo : redo;
    if (!canUseHistory(source.at(-1)) || worksheetDialogOpen() || !finishEdit()) return;
    const transaction = source.at(-1);
    if (historyBlocked(transaction)) return;
    if (undoing && submittedUndoCell(transaction)) {
        setNotice();
        return;
    }
    if (!switchSheet(transaction.sheet)) return;
    setNotice();
    // Undo may target the edit that just made a row stop matching.
    if (cursor.filterView && (transaction.restore ? !nameCommands.has(transaction.command.kind) :
        transaction.changes.some(change => cursor.filterView.hidden.has(parseAddress(change.address).row)))) clearFilter();
    if (transaction.restore) return () => runStructure(transaction.command, { transaction, undoing });
    const restored = transaction.resized ? changeDimensions(transaction.resized, undoing) :
        applyChanges(model.sheet, transaction.changes.map(({ address, previous, entry }) => ({
        address,
        entry: applyEntryDifference(undoing ? entry : previous, undoing ? previous : entry, entryAt(model.sheet, address))
    })), undoing);
    if (!restored) return;
    trackHistoryChange(transaction);
    source.pop();
    (undoing ? redo : undo).push(transaction);
    updateNotice();
    updateControls();
    session.changed();
    if (document.activeElement === document.body) grid.focus({ preventScroll: true });
}
