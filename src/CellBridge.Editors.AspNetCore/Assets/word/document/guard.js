import { Plugin } from '../../word-engine.js';
import { editing } from '../access.js';
import { suggestionTarget } from '../review/suggestions.js';
import { withoutOrigin } from './commands.js';
import { guardNotes, normalizeNotes, noteDecorations, noteWidgets } from './note-anchors.js';
import { schema } from './schema.js';
import { nextParagraphAttrs, originMark } from './serialization.js';
import { model } from './sources.js';
import { inlineEdit, recordNormalization } from './transactions.js';

const refreshedReferences = new WeakSet();

export function referenceRefresh(state) {
    const tr = state.tr.setMeta('addToHistory', false);
    refreshedReferences.add(tr);
    return tr;
}

export function documentGuard() {
    return new Plugin({
        state: noteWidgets,
        props: { decorations: noteDecorations },
        filterTransaction(tr, state) {
            if (!tr.docChanged || refreshedReferences.has(tr)) return true;
            if (editing.mode === 'suggesting') return Boolean(suggestionTarget(tr, state));
            if (!editing.canEdit) return false;
            const edit = inlineEdit(tr);
            if (edit) return !edit.before.attrs.notes || guardNotes(tr, state, edit);
            const previousProtected = [];
            let hasNotes = false;
            state.doc.forEach(node => {
                if (node.type === schema.nodes.protected) previousProtected.push(node);
                else if (node.attrs.notes) hasNotes = true;
            });
            let protectedIndex = 0;
            let lastSource = -1;
            const keys = new Set();
            let valid = true;
            tr.doc.forEach(node => {
                const { key } = node.attrs;
                if (node.attrs.notes) hasNotes = true;
                if (key !== null && keys.has(key)) valid = false;
                keys.add(key);
                const source = model.sourceByKey.get(key);
                if (source !== undefined) {
                    if (source <= lastSource) valid = false;
                    lastSource = source;
                }
                if (node.type === schema.nodes.protected) {
                    const previous = previousProtected[protectedIndex++];
                    if (!previous || !node.eq(previous)) valid = false;
                }
            });
            // A join may empty a destination, but must never orphan a native link.
            state.doc.forEach(node => {
                if (node.isTextblock && node.attrs.layout?.bookmark != null && !keys.has(node.attrs.key)) valid = false;
            });
            return valid && protectedIndex === previousProtected.length && (!hasNotes || guardNotes(tr, state));
        },
        appendTransaction(transactions, previous, state) {
            const changes = transactions.filter(tr => tr.docChanged);
            if (editing.mode === 'suggesting' || !changes.length) return null;
            const edit = changes.length === 1 && inlineEdit(changes[0]);
            const tr = state.tr;
            if (edit) {
                if (edit.before !== edit.after) normalizeParagraph(tr, edit.after, edit.pos);
                if (edit.before.attrs.notes) normalizeNotes(tr, changes[0]);
                if (tr.docChanged) recordNormalization(tr, edit);
            } else {
                const unchanged = new Set(previous.doc.children);
                state.doc.forEach((node, pos) => {
                    if (node.isTextblock && !unchanged.has(node)) normalizeParagraph(tr, node, pos);
                });
                for (const change of changes) normalizeNotes(tr, change);
            }
            if (tr.docChanged && state.storedMarks) {
                const origin = schema.marks.origin.isInSet(state.storedMarks);
                const marks = origin?.attrs.key === tr.selection.$from.parent.attrs.key
                    ? state.storedMarks : withoutOrigin(state.storedMarks);
                tr.ensureMarks(marks);
            }
            return tr.docChanged ? tr : null;
        },
    });
}

function normalizeParagraph(tr, node, pos) {
    const attrs = node.attrs.key === null ? nextParagraphAttrs(node.attrs) : node.attrs;
    if (attrs !== node.attrs) tr.setNodeMarkup(pos, null, attrs);
    const seen = new Set();
    node.forEach((run, offset) => {
        const origin = schema.marks.origin.isInSet(run.marks)?.attrs;
        const sameParagraph = origin?.key === attrs.key;
        if (sameParagraph && !seen.has(origin.id)) {
            seen.add(origin.id);
            return;
        }
        const from = pos + 1 + offset;
        tr.addMark(from, from + run.nodeSize, originMark(attrs.key, sameParagraph ? origin : null));
    });
}
