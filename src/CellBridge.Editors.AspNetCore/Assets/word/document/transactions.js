import { schema } from './schema.js';

const inlineEdits = new WeakMap();

export function inlineEdit(tr) {
    if (inlineEdits.has(tr)) return inlineEdits.get(tr);
    const edit = singleParagraphReplacement(tr);
    inlineEdits.set(tr, edit);
    return edit;
}

function singleParagraphReplacement(tr) {
    if (tr.steps.length !== 1) return null;
    const [step] = tr.steps;
    // The bundled ProseMirror engine registers ReplaceStep under this JSON ID.
    // A closed text slice inside one paragraph cannot change any block boundary or key.
    if (step.jsonID !== 'replace' || step.slice.openStart || step.slice.openEnd ||
        step.slice.content.content.some(node => !node.isText)) return null;
    const $from = tr.before.resolve(step.from);
    const before = $from.parent;
    if (before.type !== schema.nodes.paragraph || before.attrs.key === null ||
        step.to > $from.end() || step.to < step.from) return null;
    const index = $from.index(0);
    const after = tr.doc.child(index);
    return { before, after, index, pos: $from.before(), textChanged: true };
}

export function paragraphEdit(transactions) {
    let change;
    for (const tr of transactions) {
        if (!tr.docChanged) continue;
        const edit = inlineEdit(tr);
        if (!edit || (change && change.index !== edit.index)) return null;
        change = change ? { ...change, after: edit.after } : edit;
    }
    return change;
}

export function recordNormalization(tr, edit) {
    inlineEdits.set(tr, { ...edit, before: edit.after, after: tr.doc.child(edit.index), textChanged: false });
}
