import { closeHistory } from '../../word-engine.js';
import { drafts, editing, writeBlocked } from '../access.js';
import { controls } from '../controls.js';
import { applyTextFormatting } from '../document/commands.js';
import { formatting } from '../document/format.js';
import { protectedFormattingTarget } from '../document/selection.js';
import { runFormat } from '../document/serialization.js';
import { view } from '../session.js';

export let formatPainter;

export function setFormatPainter(source) {
    formatPainter = source;
    controls.painter.setAttribute('aria-pressed', String(Boolean(source)));
    controls.painterHint.textContent = source ? 'Drag to paint or select and press Enter. Esc cancels.' : '';
}

export function toggleFormatPainter() {
    const { state } = view;
    if (formatPainter) {
        setFormatPainter(null);
    } else {
        if (controls.painter.disabled || view.composing || writeBlocked() || protectedFormattingTarget(state)) return;
        const { $cursor, from, to } = state.selection;
        // A mixed selection samples the first character in document order, even when selected backwards.
        let marks = $cursor ? state.storedMarks ?? $cursor.marks() : null;
        if (!$cursor) state.doc.nodesBetween(from, to, node => {
            if (node.isText) marks ??= node.marks;
            return !marks;
        });
        if (!marks) return;
        const values = runFormat(marks);
        const changes = Object.fromEntries(formatting.map(name => [name, values[name] || null]));
        setFormatPainter({ doc: state.doc, selection: state.selection, changes });
    }
    view.focus();
}

export function paintSelection() {
    const { state } = view;
    if (!formatPainter || state.selection.empty || state.selection.eq(formatPainter.selection)) return;
    const { doc, changes } = formatPainter;
    setFormatPainter(null);
    if (!editing.canEdit || writeBlocked() || drafts.review || drafts.comment || drafts.object || view.composing ||
        state.doc !== doc || protectedFormattingTarget(state)) return;
    const tr = state.tr;
    applyTextFormatting(tr, changes);
    if (!tr.doc.eq(state.doc)) view.dispatch(closeHistory(tr));
}
