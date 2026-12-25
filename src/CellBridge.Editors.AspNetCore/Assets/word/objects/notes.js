import { Decoration, DecorationSet, Plugin } from '../../word-engine.js';
import { drafts } from '../access.js';
import { noteEdit, objects } from '../controls.js';
import { blockText } from '../document/blocks.js';
import { noteLabel } from '../document/preview.js';
import { model, reviewBlock } from '../document/sources.js';
import { updateReviewControls } from '../review/controls.js';
import { dirty } from '../save/changes.js';
import { showNotice } from '../save/notice.js';
import { view } from '../session.js';
import { clearTableCell } from '../tables/selection.js';
import { updateObjectControls } from './controls.js';
import { closeObjectEdit, submitObjectEdit } from './editor.js';
import { canInsertNote, canOpenNote, noteNames, sameNote, validNoteText } from './note-model.js';
import { objectChanged } from './values.js';

function openNote(block, reference, trigger) {
    const { editor, label, text, error, remove } = noteEdit;
    const insert = !trigger;
    const key = block.attrs.key;
    const pending = drafts.object = {
        kind: 'reference', action: 'note', key, trigger, reference, insert,
        anchorText: blockText(block), initial: { text: reference.text },
    };
    clearTableCell();
    text.value = reference.text;
    label.textContent = noteLabel(reference);
    remove.hidden = insert;
    remove.title = 'Delete ' + label.textContent.toLowerCase();
    objects.status.textContent = error.textContent = '';
    editor.hidden = false;
    if (insert) {
        pending.offset = view.state.selection.$cursor.parentOffset;
    } else {
        pending.preview = [...trigger.childNodes];
        trigger.replaceChildren(editor);
    }
    updateReviewControls();
    text.focus({ preventScroll: true });
    text.select();
    text.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
}

function insertNote(kind) {
    if (canInsertNote()) openNote(view.state.selection.$cursor.parent, { kind, text: '' });
}

function activateNote(event) {
    const target = event.target.closest('[data-word-note]');
    if (!target || !canOpenNote() || event.defaultPrevented || event.isComposing || event.repeat) return;
    if (event.type === 'keydown') {
        if (event.key !== 'Enter' && event.key !== ' ') return;
        event.preventDefault();
    } else {
        const selection = document.getSelection();
        if (!selection.isCollapsed && selection.containsNode(target, true)) return;
    }
    const { wordNote: kind, noteId, noteKey } = target.dataset;
    if (!Object.hasOwn(noteNames, kind) || !Number.isSafeInteger(Number(noteId))) return;
    const key = Number(noteKey);
    const current = reviewBlock(key);
    if (!current) return;
    const { attrs } = current.block;
    const source = model.sourceByKey.get(key);
    const notes = current.block.isTextblock ? attrs.notes : attrs.layout?.footnotes;
    const reference = notes?.find(note => note.kind === kind && note.id === Number(noteId));
    const row = view.nodeDOM(current.pos)?.querySelector(
        `.word-footnote[data-word-note="${kind}"][data-note-id="${Number(noteId)}"]`);
    // Typing or splitting a paragraph can move a marker before its source is saved.
    // Always check the exact new source and offset after the text flush.
    const moved = current.block.isTextblock && dirty();
    if (!row || !reference?.canEdit || model.reviewsBySource.has(source) ||
        !moved && !sameNote(model.revision.layout?.blocks[source], reference)) {
        showNotice('This note has changed. Reopen the document before editing it.');
        return;
    }
    openNote(current.block, reference, row);
}

export function noteCommands() {
    return ['footnote', 'endnote'].map(kind => ({
        id: 'word-insert-' + kind, label: 'Insert ' + kind,
        shortcut: kind === 'footnote' ? 'Control+Alt+F' : 'Control+Alt+D',
        run: () => insertNote(kind),
    }));
}

// The input is a view-only widget. Re-resolve the paragraph if flushing
// text refreshed a cached contents row elsewhere in the document.
function noteDraft({ doc }) {
    const pending = drafts.object;
    if (pending?.action !== 'note' || !pending.insert) return;
    const current = reviewBlock(pending.key, doc);
    if (!current) return;
    const start = current.pos + 1;
    const spec = { stopEvent: () => true, ignoreSelection: true, marks: [] };
    return DecorationSet.create(doc, [
        Decoration.widget(start + pending.offset, () => {
            const marker = document.createElement('span');
            marker.className = 'word-note-position';
            marker.setAttribute('aria-hidden', 'true');
            return marker;
        }, { ...spec, key: 'note-position', side: -1 }),
        Decoration.widget(start + current.block.content.size, noteEdit.editor, { ...spec, key: 'note-draft' }),
    ]);
}

export function bindNotes() {
    const { button, editor, text, error, apply, cancel, remove } = noteEdit;
    const plugin = new Plugin({ props: { decorations: noteDraft } });
    view.setProps({ plugins: [...(view.props.plugins ?? []), plugin] });
    button.addEventListener('click', () => {
        if (button.getAttribute('aria-expanded') === 'true') return window.CellBridgeMenu.close(true);
        if (!canInsertNote()) return;
        button.setAttribute('aria-expanded', 'true');
        window.CellBridgeMenu.open({
            anchor: button, id: 'word-note-menu', label: button.getAttribute('aria-label'), items: noteCommands(),
            onClose: () => button.setAttribute('aria-expanded', 'false'),
        });
    });
    view.dom.addEventListener('click', activateNote);
    view.dom.addEventListener('keydown', event => {
        if (!event.ctrlKey || !event.altKey || event.shiftKey || event.metaKey) return activateNote(event);
        const key = event.key.toLowerCase();
        if (event.defaultPrevented || event.isComposing || event.getModifierState('AltGraph') ||
            (key !== 'f' && key !== 'd') || !canInsertNote()) return;
        event.preventDefault();
        if (!event.repeat) insertNote(key === 'f' ? 'footnote' : 'endnote');
    });
    text.addEventListener('input', () => {
        if (drafts.object?.action !== 'note' || drafts.object.saving) return;
        if (drafts.object.saveFailed || validNoteText(text.value)) {
            text.removeAttribute('aria-invalid');
            error.textContent = '';
            drafts.object.saveFailed = false;
        }
        updateObjectControls();
    });
    editor.addEventListener('mousedown', event => {
        // Keep focus inside the row on browsers that don't focus clicked buttons.
        if (event.target.closest('button')) event.preventDefault();
    });
    apply.addEventListener('click', () => void submitObjectEdit());
    cancel.addEventListener('click', () => closeObjectEdit());
    remove.addEventListener('click', () => void submitObjectEdit({ removeNote: true }));
    editor.addEventListener('keydown', event => {
        if (event.isComposing || event.key !== 'Escape' && !(event.key === 'Enter' && event.target === text) &&
            !((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's')) return;
        event.preventDefault();
        if (drafts.object.saving) return;
        if (event.key === 'Escape' || !objectChanged() && !drafts.object.insert) closeObjectEdit();
        else void submitObjectEdit();
    });
    editor.addEventListener('focusout', event => {
        if (drafts.object?.action !== 'note' || drafts.object.saving || drafts.object.saveFailed ||
            editor.contains(event.relatedTarget)) return;
        if (!objectChanged()) closeObjectEdit(undefined, { focus: false });
        else void submitObjectEdit({ blur: true });
    });
}
