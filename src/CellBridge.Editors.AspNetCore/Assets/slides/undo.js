import { byId, fields } from './dom.js';
import { busy, mayAuthor } from './guards.js';
import { future, history } from './history.js';
import { interaction, model, selection } from './state.js';

export function createUndo({ notifyChange, runEdit, selectObject, selectSlide, textEditor }) {
    function moveHistory(redo) {
        if (byId(redo ? 'redo' : 'undo').disabled || !mayAuthor() || busy(false)) return;
        interaction.typing = null;
        const stack = redo ? future : history;
        const action = stack.at(-1);
        if (action.restore) {
            void runEdit({ kind: 'restore' }, { action, redo });
            return;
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

    byId('undo').addEventListener('click', () => moveHistory(false));
    byId('redo').addEventListener('click', () => moveHistory(true));

    return { moveHistory };
}
