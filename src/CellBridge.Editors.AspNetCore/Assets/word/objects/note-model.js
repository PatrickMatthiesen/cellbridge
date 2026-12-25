import { drafts, editing, objectEditsAvailable } from '../access.js';
import { linkDialog, noteEdit, paragraphDialog } from '../controls.js';
import { blockText, paragraphText } from '../document/blocks.js';
import { schema } from '../document/schema.js';
import { nativeFormattingTargetIsProtected } from '../document/selection.js';
import { model, reviewBlock } from '../document/sources.js';
import { dirty } from '../save/changes.js';
import { sync, view } from '../session.js';

export const noteNames = { footnote: 'Footnote', endnote: 'Endnote' };

export function canOpenNote() {
    return editing.canEdit && objectEditsAvailable() && !drafts.object && !drafts.comment &&
        !linkDialog.open && !paragraphDialog.open && !view.composing && !sync.peerRefreshPending;
}

export function canInsertNote() {
    if (!canOpenNote()) return false;
    const { $cursor } = view.state.selection;
    if (!$cursor || nativeFormattingTargetIsProtected()) return false;
    if ($cursor.parent.rangeHasMark(0, $cursor.parent.content.size, schema.marks.link)) return false;
    const source = model.sourceByKey.get($cursor.parent.attrs.key);
    // A new paragraph has no source or capabilities until the text flush.
    return source == null ? dirty() :
        model.revision.layout?.blocks[source]?.canInsertNote === true && !model.reviewsBySource.has(source);
}

export function validNoteText(text) {
    return text.length <= 1024 && /\P{White_Space}/u.test(text) &&
        !/[\u0000-\u001f\u0085\u2028\u2029\ud800-\udfff\ufffe\uffff]/u.test(text);
}

export function validateNote() {
    if (validNoteText(noteEdit.text.value)) return true;
    noteEdit.error.textContent = 'Enter a single line of up to 1,024 characters without tabs.';
    noteEdit.text.setAttribute('aria-invalid', 'true');
    noteEdit.text.focus();
    return false;
}

export function sameNote(layout, reference) {
    return layout?.footnotes?.some(note => note.canEdit === true && note.id === reference.id &&
        note.kind === reference.kind && note.offset === reference.offset &&
        note.number === reference.number && note.text === reference.text);
}

// A conflict can replace editable note widgets with read-only previews.
// Keep the field and the local draft in the same row for recovery.
export function reconnectNote(pending) {
    if (pending.insert || noteEdit.editor.isConnected) return;
    const current = reviewBlock(pending.key);
    const index = current?.block.attrs.notes?.indexOf(pending.reference);
    if (index == null || index < 0) return;
    const row = view.nodeDOM(current.pos).querySelectorAll('.word-footnote')[index];
    if (!row) return;
    pending.trigger = row;
    pending.preview = [...row.childNodes];
    row.replaceChildren(noteEdit.editor);
}

export function noteCommand(pending, change) {
    const { key, reference, insert, offset, anchorText } = pending;
    const source = model.sourceByKey.get(key);
    const layout = model.revision.layout?.blocks[source];
    const current = reviewBlock(key);
    const saved = model.revision.paragraphs.find(paragraph => paragraph.source === source);
    const { $cursor } = view.state.selection;
    const validTarget = insert ? layout?.canInsertNote === true && $cursor?.parent.attrs.key === key &&
        $cursor.parentOffset === offset : sameNote(layout, reference);
    if (dirty() || !objectEditsAvailable() || sync.peerRefreshPending || source == null || !current || !saved ||
        model.reviewsBySource.has(source) || blockText(current.block) !== anchorText || paragraphText(saved) !== anchorText ||
        !validTarget) {
        pending.stale = true;
        throw new Error('This note or paragraph changed or is no longer editable. Copy your draft before reopening the document.');
    }
    const name = noteNames[reference.kind];
    if (insert) return { kind: 'insert' + name, source, offset, text: change.text };
    const noteId = reference.id;
    return change.delete ? { kind: 'delete' + name, source, noteId }
        : { kind: 'edit' + name, source, noteId, text: change.text };
}
