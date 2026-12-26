import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { assertSameNode, closeAfterTest } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const markup = await readFile(new URL('Word.html', assets), 'utf8');
const { outputFiles: [script] } = await build({
    stdin: {
        resolveDir: fileURLToPath(assets),
        contents: `
            export { EditorState, TextSelection, undo, redo, closeHistory } from './word-engine.js';
            export { editing } from './word/access.js';
            export { clipboardProps } from './word/document/clipboard.js';
            export { enterParagraph, joinParagraphs, insertPageBreak } from './word/document/commands.js';
            export { documentGuard } from './word/document/guard.js';
            export { makeDocument, mapSavedSources, serialize } from './word/document/serialization.js';
            export { model, installSources } from './word/document/sources.js';
            export { editorHistory } from './word/save/history.js';
            export { mergeParagraphs } from './word/save/merge.js';
            export { mountBodyView, startSession, view } from './word/session.js';
        `,
    },
    bundle: true, globalName: 'word', format: 'iife', write: false,
});

const notes = [
    { kind: 'footnote', id: 2, number: '1', offset: 1, text: 'First', canEdit: true },
    { kind: 'endnote', id: 2, number: 'i', offset: 4, text: 'Second', canEdit: true },
];
const anchor = ({ kind, id, offset }) => ({ kind, id, offset });

function open(t, rows = [['A😀BC', notes], ['Plain']]) {
    const { window } = new JSDOM(markup, { runScripts: 'outside-only' });
    window.eval(script.text);
    window.CellBridgeSession = () => ({});
    const api = window.word;
    api.startSession({});
    Object.assign(api.editing, { mode: 'editing', allowEditing: true, canEdit: true });
    const { model } = api;
    model.revision = {
        paragraphs: rows.map(([text, footnotes, readOnly = false], source) => ({
            source, style: 'normal', align: 'left', runs: [{ text, sourceRun: 0 }], readOnly,
            ...(footnotes && !readOnly ? { noteAnchors: footnotes.map(anchor) } : {}),
        })),
        layout: { blocks: rows.map(([, footnotes]) => ({ footnotes })) },
    };
    model.baseline = api.makeDocument(model.revision.paragraphs, model);
    const guard = api.documentGuard();
    api.mountBodyView(window.document.body, {
        state: api.EditorState.create({ doc: model.baseline, plugins: [guard, api.editorHistory] }),
    });
    const { view } = api;
    closeAfterTest(t, window, undefined, view);
    const select = pos => view.dispatch(view.state.tr.setSelection(api.TextSelection.create(view.state.doc, pos)));
    const run = command => assert.ok(command(view.state, view.dispatch));
    const paragraphs = () => structuredClone(api.serialize(view.state.doc, model));
    const offsets = () => paragraphs().map(row => row.noteAnchors?.map(note => note.offset) ?? []);
    function save() {
        const saved = paragraphs().map((row, source) => ({ ...row, source }));
        api.installSources(api.mapSavedSources(view.state.doc, saved));
        model.baseline = view.state.doc;
        model.revision.paragraphs = saved;
    }
    return { api, view, model, guard, select, run, paragraphs, offsets, save };
}

test('editable note widgets stay out of text and carry only native anchors through save and history', t => {
    const { api, view, guard, paragraphs, offsets, run, save } = open(t);
    const row = view.dom.firstElementChild;
    assert.equal(view.state.doc.firstChild.textContent, 'A😀BC');
    assert.equal(row.querySelector('sup').previousSibling.textContent, 'A');
    assert.deepEqual([...row.querySelectorAll('.word-footnote')].map(node => node.textContent), ['1. First', 'Endnote i. Second']);
    const body = row.querySelector('.word-footnote');
    body.textContent = 'Draft';
    api.editing.canEdit = false;
    view.setProps({ editable: () => false });
    assertSameNode(row.querySelector('.word-footnote'), body);
    assert.equal(body.textContent, 'Draft');
    api.editing.canEdit = true;
    const widgets = guard.props.decorations(view.state).find();
    assert.ok(widgets.every(widget => widget.spec.stopEvent() && widget.spec.ignoreSelection));
    assert.deepEqual(paragraphs()[0].noteAnchors, notes.map(anchor));
    assert.ok(!('noteAnchors' in paragraphs()[1]));
    view.dispatch(view.state.tr.insertText('😀', 1));
    assert.deepEqual(offsets(), [[3, 6], []]);
    view.dispatch(api.closeHistory(view.state.tr.insertText('X', 1, 8)));
    assert.deepEqual(offsets(), [[1, 1], []]);
    save();
    run(api.undo);
    assert.deepEqual(offsets(), [[3, 6], []]);
    run(api.redo);
    assert.deepEqual(offsets(), [[1, 1], []]);
    assert.deepEqual(paragraphs()[0].noteAnchors.map(note => note.kind), ['footnote', 'endnote']);
    assert.equal(api.mapSavedSources(view.state.doc, [{ ...paragraphs()[0], noteAnchors: [] }, paragraphs()[1]]), null);
});

test('split, join and page break move notes between paragraphs and keep exact history after saving', t => {
    const { api, view, select, run, offsets, save } = open(t);
    select(2);
    run(api.enterParagraph);
    assert.deepEqual(offsets(), [[1], [3], []]);
    save();
    run(api.undo);
    assert.deepEqual(offsets(), [[1, 4], []]);
    run(api.redo);
    assert.deepEqual(offsets(), [[1], [3], []]);
    view.dispatch(api.closeHistory(view.state.tr));
    run(api.joinParagraphs('backward'));
    assert.deepEqual(offsets(), [[1, 4], []]);
    save();
    run(api.undo);
    assert.deepEqual(offsets(), [[1], [3], []]);
    run(api.redo);
    assert.deepEqual(offsets(), [[1, 4], []]);
    select(4);
    run(api.insertPageBreak);
    assert.deepEqual(offsets(), [[1], [1], []]);
    run(api.undo);
    assert.deepEqual(offsets(), [[1, 4], []]);
});

test('multiline paste repositions markers on the preserved suffix and ordinary edits keep widgets', t => {
    const { api, view, select, offsets, run } = open(t);
    select(4);
    const slice = api.clipboardProps.clipboardTextParser('x\nyz');
    api.clipboardProps.handlePaste(view, {}, slice);
    assert.deepEqual(offsets(), [[1], [3], []]);
    run(api.undo);
    assert.deepEqual(offsets(), [[1, 4], []]);
    view.dispatch(view.state.tr.insertText('!', view.state.doc.firstChild.nodeSize + 1));
    assert.deepEqual(offsets(), [[1, 4], []]);
    assert.equal(view.dom.querySelectorAll('.word-footnote').length, 2);
});

test('ordinary transactions cannot forge notes, delete a marked block or move notes past a protected block', t => {
    const { view, offsets, paragraphs } = open(t, [['A😀BC', notes], ['Locked', notes, true], ['Plain']]);
    const original = view.state.doc;
    view.dispatch(view.state.tr.setNodeAttribute(0, 'notes', [...notes, notes[0]]));
    assert.equal(view.state.doc, original);
    view.dispatch(view.state.tr.delete(0, original.firstChild.nodeSize));
    assert.equal(view.state.doc, original);
    // A replacement may preserve all the protected nodes but would map both
    // markers to the end of the last paragraph across the locked row.
    view.dispatch(view.state.tr.replaceWith(0, original.content.size, original.content));
    assert.equal(view.state.doc, original);
    const last = original.firstChild.nodeSize + 1;
    view.dispatch(view.state.tr.setNodeAttribute(0, 'notes', null).setNodeAttribute(last, 'notes', notes));
    assert.deepEqual(offsets(), [[1, 4], [], []]);
    assert.ok(!('noteAnchors' in paragraphs()[1]));
    assert.equal(view.dom.children[1].querySelectorAll('.word-footnote').length, 2);
});

test('stale save reconciliation rejects changed anchors or note bodies even when body text is unchanged', t => {
    const { api, model, view, paragraphs } = open(t);
    const base = model.revision;
    view.dispatch(view.state.tr.insertText('!', view.state.doc.content.size - 1));
    const merge = fresh => api.mergeParagraphs(view.state.doc, paragraphs(), base, fresh, model);
    assert.ok(merge(structuredClone(base)));
    const moved = structuredClone(base);
    moved.paragraphs[0].noteAnchors[0].offset++;
    assert.equal(merge(moved), null);
    const changed = structuredClone(base);
    changed.layout.blocks[0].footnotes[0].text = 'Changed by peer';
    assert.equal(merge(changed), null);
});

test('typing at a marker, replacing adjacent text and deleting through a marker preserve note order', t => {
    const { api, view, run, offsets } = open(t);
    view.dispatch(view.state.tr.insertText('x', 2));
    assert.deepEqual(offsets(), [[1, 5], []]);
    view.dispatch(api.closeHistory(view.state.tr.insertText('Y', 2, 6)));
    assert.deepEqual(offsets(), [[1, 2], []]);
    view.dispatch(api.closeHistory(view.state.tr.delete(1, 4)));
    assert.deepEqual(offsets(), [[0, 0], []]);
    assert.deepEqual([...view.dom.querySelectorAll('sup')].map(node => node.dataset.wordNote), ['footnote', 'endnote']);
    run(api.undo);
    assert.deepEqual(offsets(), [[1, 2], []]);
    run(api.undo);
    assert.deepEqual(offsets(), [[1, 5], []]);
    view.dispatch(view.state.tr.delete(1, 6).insertText('XY', 1));
    assert.deepEqual(offsets(), [[2, 2], []]);
});

test('reject links and joins exceeding the native anchor limit before saving', t => {
    const eight = Array.from({ length: 8 }, (_, i) => ({ ...notes[0], id: i + 1, number: String(i + 1) }));
    const { view } = open(t, [['Left', eight], ['Right', [notes[1]]]]);
    const original = view.state.doc;
    view.dispatch(view.state.tr.addMark(1, 3, view.state.schema.marks.link.create({ value: 'https://example.com' })));
    assert.equal(view.state.doc, original);
    view.dispatch(view.state.tr.join(original.firstChild.nodeSize));
    assert.equal(view.state.doc, original);
});
