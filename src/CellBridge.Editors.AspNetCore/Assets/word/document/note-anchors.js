import { Decoration, DecorationSet, DOMSerializer } from '../../word-engine.js';
import { drafts, objectEditsAvailable } from '../access.js';
import { editorHistory } from '../save/history.js';
import { noteBody, noteMarker } from './preview.js';
import { schema } from './schema.js';
import { sameNoteAnchors } from './serialization.js';
import { inlineEdit } from './transactions.js';

// Keep the marker with the preceding text when typing or splitting at its position.
// A replacement spanning the marker leaves it at the end of the replacement.
function mapPosition(tr, selection, pos) {
    let deleted = false;
    for (let i = 0; i < tr.steps.length; i++) {
        const step = tr.steps[i];
        if (step.jsonID === 'replace' && step.from < pos && pos < step.to &&
            !step.slice.openStart && !step.slice.openEnd && step.slice.content.firstChild?.isTextblock) {
            // Structured paste rebuilds the entire paragraph around the cursor.
            // Its step map sees a deleted block, including the two unchanged ends.
            const cursor = tr.mapping.slice(0, i).map(selection.from);
            const original = tr.docs[i].nodeAt(step.from);
            const offset = cursor - step.from - 1;
            const { firstChild, lastChild } = step.slice.content;
            if (original?.isTextblock && step.to === step.from + original.nodeSize &&
                firstChild.attrs.key === original.attrs.key && offset >= 0 && offset <= original.content.size &&
                step.slice.size >= original.nodeSize && firstChild.textContent.startsWith(original.textContent.slice(0, offset)) &&
                lastChild.textContent.endsWith(original.textContent.slice(offset))) {
                if (pos > cursor || pos === cursor && deleted) pos += step.slice.size - original.nodeSize;
                deleted = false;
                continue;
            }
            pos = step.from + step.slice.size - 1;
            deleted = false;
        } else {
            // Paste can delete and insert in separate steps of the same transaction.
            const assoc = deleted || step.from < step.to ? 1 : -1;
            deleted = step.jsonID === 'replace' && !step.slice.size && step.from < pos && pos <= step.to;
            pos = tr.mapping.maps[i].map(pos, assoc);
        }
    }
    return pos;
}

const changes = new WeakMap();
const maxParagraphNotes = 8; // WordEditingPackage.MaxParagraphNoteReferences

// Only the old document supplies notes. Paragraph splits can copy attrs and
// joins can discard them, so project positions independently of the new attrs.
export function guardNotes(tr, state, edit) {
    // Undo and Redo replay both the text steps and the exact attribute changes.
    if (tr.getMeta(editorHistory)) return true;
    if (tr.steps.some(step => step.attr === 'notes')) return false;
    const mapped = new Map();
    const originals = new Set();
    let region = 0;
    let valid = true;
    function project(block, pos) {
        if (!block.isTextblock) region++;
        const notes = block.attrs.notes;
        if (!notes || !valid) return;
        originals.add(notes);
        for (const note of notes) {
            const target = mapPosition(tr, state.selection, pos + 1 + note.offset);
            const $target = tr.doc.resolve(target);
            if (!$target.parent.isTextblock) {
                valid = false;
                return;
            }
            const start = $target.before();
            if (!mapped.has(start)) mapped.set(start, { region, notes: [] });
            const group = mapped.get(start);
            if (group.region !== region || group.notes.length === maxParagraphNotes) {
                valid = false;
                return;
            }
            const offset = $target.parentOffset;
            group.notes.push(offset === note.offset ? note : { ...note, offset });
        }
    }
    if (edit) project(edit.before, edit.pos);
    else tr.before.forEach(project);
    if (!valid) return false;

    const updates = [];
    region = 0;
    function compare(block, pos) {
        if (!block.isTextblock) region++;
        const group = mapped.get(pos);
        const notes = block.attrs.notes;
        if (notes && !originals.has(notes) || group && (group.region !== region || block.attrs.layout?.bookmark != null ||
            block.rangeHasMark(0, block.content.size, schema.marks.link))) {
            valid = false;
            return;
        }
        if (!sameNoteAnchors(notes, group?.notes) || group && block.attrs.key === null) {
            updates.push({ pos, notes: group?.notes ?? null });
        }
    }
    if (edit) compare(edit.after, edit.pos);
    else tr.doc.forEach(compare);
    if (updates.length) changes.set(tr, updates);
    return valid;
}

export function normalizeNotes(tr, change) {
    // AttrStep has an empty position map and records the old offsets in history.
    for (const { pos, notes } of changes.get(change) ?? []) tr.setNodeAttribute(pos, 'notes', notes);
}

function widgets(doc, editable) {
    const decorations = [];
    doc.forEach(({ attrs, content }, pos) => {
        if (!attrs.notes) return;
        const { key, notes } = attrs;
        notes.forEach((note, index) => {
            const id = key + '-' + note.kind + '-' + note.id + '-' + editable;
            const spec = { marks: [], stopEvent: () => true, ignoreSelection: true };
            const render = build => view => DOMSerializer.renderSpec(view.dom.ownerDocument, build(note, key)).dom;
            decorations.push(
                Decoration.widget(pos + 1 + note.offset, render(noteMarker),
                    { ...spec, key: 'marker-' + id, side: index - notes.length }),
                Decoration.widget(pos + 1 + content.size, render(noteBody),
                    { ...spec, key: 'body-' + id, side: index + 1 }));
        });
    });
    return DecorationSet.create(doc, decorations);
}

export const noteWidgets = {
    init: () => ({}),
    apply(tr, previous) {
        if (!tr.docChanged) return previous;
        const edit = inlineEdit(tr);
        if (!edit || edit.before.attrs.notes || !previous.decorations) return {};
        return { editable: previous.editable, decorations: previous.decorations.map(tr.mapping, tr.doc) };
    },
};

export function noteDecorations(state) {
    const cache = this.getState(state);
    // A conflicting save can disable editing while the draft still owns the widget DOM.
    const editable = drafts.object?.action === 'note' || objectEditsAvailable();
    if (cache.editable !== editable) {
        cache.decorations = widgets(state.doc, editable);
        cache.editable = editable;
    }
    return cache.decorations;
}
