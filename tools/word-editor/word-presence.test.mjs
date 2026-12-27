import assert from 'node:assert/strict';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const markup = await readAsset('Word.html');
const { outputFiles: [script] } = await build({
    stdin: {
        resolveDir: fileURLToPath(new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url)),
        contents: `
            export { Decoration, DecorationSet, EditorState } from './word-engine.js';
            export { createPresence } from './editor-presence.js';
            export { drafts } from './word/access.js';
            export { makeDocument } from './word/document/serialization.js';
            export { model } from './word/document/sources.js';
            export { wordPresence } from './word/presence.js';
            export { mountBodyView, view } from './word/session.js';
        `,
    },
    bundle: true, globalName: 'word', format: 'iife', write: false,
});

function open(t, { editable = true, text = 'Alpha', table } = {}) {
    const { window } = new JSDOM(markup, { runScripts: 'outside-only' });
    window.eval(script.text);
    const { document, word } = window;
    const editor = document.getElementById('editor');
    const { model, drafts, wordPresence: presence } = word;
    model.revision = table ? { layout: { blocks: [{}, { table }, {}] } } : {};
    model.baseline = word.makeDocument([text, 'Protected', 'Omega'].map((value, source) => ({
        source, readOnly: source === 1, style: 'normal', align: 'left', runs: [{ text: value }],
    })), model);
    word.mountBodyView(editor, { state: word.EditorState.create({ doc: model.baseline }), editable: () => editable });
    const { view } = word;
    closeAfterTest(t, window, undefined, view);
    const selection = document.getSelection();
    const [first, protectedBlock, last] = Array.from(view.dom.children, element => element.firstChild.firstChild ?? element.firstChild);
    Object.defineProperties(document.documentElement, { clientHeight: { value: 700 }, clientWidth: { value: 900 } });
    Object.defineProperty(document.getElementById('editor-chrome'), 'offsetHeight', { value: 100 });
    Object.defineProperty(document.getElementById('word-status-bar'), 'offsetHeight', { value: 40 });
    const measured = [];
    window.Range.prototype.getClientRects = function () {
        assertSameNode(this.startContainer, this.endContainer);
        measured.push([this.startContainer, this.startOffset, this.endOffset]);
        return [new window.DOMRect(80 + this.startOffset * 12, this.startContainer === first ? 200 : 450,
            (this.endOffset - this.startOffset) * 12, 24)];
    };
    return { window, editor, drafts, presence, view, selection, first, protectedBlock, last, measured };
}

for (const editable of [true, false]) {
    test(`Word shares only body positions in ${editable ? 'editing' : 'viewing'} mode`, t => {
        const { presence, selection, first, protectedBlock, last, drafts, view } = open(t, { editable });
        assert.equal(presence.read(), null);
        selection.setBaseAndExtent(last, 2, first, 3);
        assert.deepEqual({ ...presence.read() }, { anchor: 11, head: 4 });
        assert.equal(presence.describe(presence.read()), 'Paragraph 1');
        selection.collapse(last, 4);
        assert.deepEqual({ ...presence.read() }, { anchor: 13, head: 13 });
        assert.equal(presence.describe(presence.read()), 'Paragraph 3');
        selection.setBaseAndExtent(protectedBlock, 0, protectedBlock, 2);
        assert.equal(presence.read(), null);
        selection.collapse(first, 1);
        drafts.object = { kind: 'text' };
        assert.equal(presence.read(), null);
        drafts.object = undefined;
        view.dispatch(view.state.tr.insertText('private', 1));
        selection.collapse(last, 1);
        assert.deepEqual({ ...presence.read() }, { anchor: 10, head: 10 });
        const measured = [];
        view.coordsAtPos = pos => { measured.push(pos); return { top: 200, bottom: 220, left: 80, right: 80 }; };
        assert.equal(presence.markers({ anchor: 10, head: 10 }).length, 1);
        assert.deepEqual(measured, [17]);
    });
}

test('Word shares table coordinates across merged cells and reveals a cell without opening its editor', t => {
    const cell = { paragraphs: [{ offset: 0, style: 'normal', runs: [{ text: 'Entry' }] }] };
    const table = { columns: [1200, 1200], rows: [
        { cells: [{ ...cell, rowSpan: 2 }, cell] }, { cells: [cell] },
    ] };
    const { presence, drafts, selection, view, window } = open(t, { table, editable: false });
    const target = view.dom.querySelector('tr:last-child td');
    selection.collapse(target.firstChild, 0);
    const address = { table: 0, row: 1, column: 1 };
    assert.deepEqual({ ...presence.read() }, address);
    selection.removeAllRanges();
    drafts.object = { kind: 'text', cell: target };
    assert.deepEqual({ ...presence.read() }, address);
    drafts.object = null;
    const copy = target.parentElement.cloneNode(true);
    copy.setAttribute('inert', '');
    target.parentElement.before(copy);
    target.closest('.word-table-wrap').getBoundingClientRect = () => new window.DOMRect(80, 120, 420, 400);
    target.getBoundingClientRect = () => new window.DOMRect(300, 240, 260, 80);
    const [marker] = presence.markers(address);
    assert.equal(marker.kind, 'range');
    assert.equal(marker.rect.left, 300);
    assert.equal(marker.clip.right, 500);
    assert.equal(presence.describe(address), 'Table 1, row 2, column 2');
    assert.equal(presence.describe({ ...address, table: 1 }), '');
    let revealed = false;
    target.scrollIntoView = () => { revealed = true; };
    window.scrollBy = () => {};
    assert.equal(presence.jump(address), true);
    assert.ok(revealed);
    assert.equal(drafts.object, null);
});

test('Word maps caret offsets across a local insertion and skips paragraphs without a saved position', t => {
    const { view, selection, presence } = open(t);
    view.dispatch(view.state.tr.insertText('private', 3));
    function select(pos) {
        const { node, offset } = view.domAtPos(pos);
        selection.collapse(node, offset);
    }
    select(7);
    assert.deepEqual({ ...presence.read() }, { anchor: 3, head: 3 });
    select(11);
    assert.deepEqual({ ...presence.read() }, { anchor: 4, head: 4 });
    const block = view.state.doc.firstChild;
    view.dispatch(view.state.tr.insert(0, block.type.create({ ...block.attrs, key: 'local' }, block.content)));
    select(4);
    assert.equal(presence.read(), null);
    assert.equal(presence.describe({ anchor: 4, head: 4 }), 'Paragraph 2');
});

function assertMeasurement([node, from, to], expected, start, end) {
    assertSameNode(node, expected);
    assert.deepEqual([from, to], [start, end]);
}

test('Word measures the head and selected text in both directions without highlighting protected blocks', t => {
    const { presence, first, last, measured } = open(t);
    const forward = presence.markers({ anchor: 3, head: 12 });
    assert.deepEqual(Array.from(forward, marker => marker.kind), ['caret', 'selection', 'selection']);
    assert.equal(forward[0].rect.left, 116);
    assert.equal(forward[0].rect.top, 450);
    assert.deepEqual({ ...forward[0].clip }, { top: 110, bottom: 652, left: 0, right: 900 });
    assertMeasurement(measured.at(-2), last, 0, 3);
    assertMeasurement(measured.at(-1), first, 2, 5);
    const reverse = presence.markers({ anchor: 12, head: 3 });
    assert.equal(reverse[0].rect.left, 104);
    assert.equal(reverse[0].rect.top, 200);
    assertMeasurement(measured.at(-2), first, 2, 5);
    assertMeasurement(measured.at(-1), last, 0, 3);
});

test('Word skips zero-width widgets without dropping adjacent selected characters', t => {
    const { window, presence, selection, view, measured } = open(t);
    const marker = window.document.createElement('sup');
    marker.textContent = '1';
    const { Decoration, DecorationSet } = window.word;
    const notes = DecorationSet.create(view.state.doc, [Decoration.widget(3, marker, { side: -1, marks: [] })]);
    view.setProps({ decorations: () => notes });
    selection.collapse(marker.firstChild, 0);
    assert.equal(presence.read(), null);
    for (const location of [{ anchor: 1, head: 6 }, { anchor: 6, head: 1 }]) {
        measured.length = 0;
        const markers = presence.markers(location);
        assert.equal(markers.length, 3);
        const parts = measured.slice(1).map(([node, from, to]) => node.data.slice(from, to));
        if (location.anchor < location.head) parts.reverse();
        assert.deepEqual(parts, ['Al', 'pha']);
    }
});

test('Word limits range measurements and rejects invalid positions before measuring', t => {
    const { presence, measured, first } = open(t, { text: 'a'.repeat(50000) });
    for (const bad of [null, {}, { head: 1, anchor: '2' }, ...[-1, 0, 1.5, 50002, 50003, 1e9, NaN].map(head => ({ anchor: 1, head }))]) {
        assert.equal(presence.describe(bad), '');
        assert.equal(presence.markers(bad).length, 0);
        assert.equal(typeof presence.jump(bad), 'string');
    }
    assert.equal(measured.length, 0);
    assert.equal(presence.markers({ anchor: 1, head: 50001 }).length, 2);
    assertMeasurement(measured.at(-1), first, 50000 - 4096, 50000);
});

test('Word scrolls once below the toolbar, preserving focus, selection, and draft', t => {
    const { window, presence, selection, first, drafts, view, editor } = open(t);
    const scrolls = [];
    window.scrollBy = options => scrolls.push({ ...options });
    const draft = drafts.comment = { value: 'private' };
    view.focus();
    selection.setBaseAndExtent(first, 3, first, 1);
    const state = view.state;
    view.coordsAtPos = () => new window.DOMRect(90, 1500 - (scrolls[0]?.top ?? 0), 0, 20);
    const location = { anchor: 1, head: 12 };
    assert.equal(presence.jump(location), true);
    presence.markers(location);
    assert.deepEqual(scrolls, [{ top: 1129, left: 0, behavior: 'instant' }]);
    assert.equal(view.state, state);
    assert.equal(drafts.comment, draft);
    assertSameNode(window.document.activeElement, view.dom);
    assert.equal(selection.anchorOffset, 3);
    assert.equal(selection.focusOffset, 1);

    let notices = 0;
    window.ResizeObserver = class { observe() {} disconnect() {} };
    const stop = presence.observe(() => notices++);
    editor.dispatchEvent(new window.Event('word-pagination'));
    stop();
    editor.dispatchEvent(new window.Event('word-pagination'));
    assert.equal(notices, 1);
});

test('Word observes the editor only while another collaborator is present', t => {
    const { window, presence, editor, view } = open(t);
    const mutations = new Set(), sizes = new Set();
    window.MutationObserver = class {
        observe(target, options) {
            assertSameNode(target, view.dom);
            assert.ok(options.subtree);
            mutations.add(this);
        }
        disconnect() { mutations.delete(this); }
    };
    window.ResizeObserver = class {
        observe(element) { if (element === editor) sizes.add(this); }
        disconnect() { sizes.delete(this); }
    };
    const channel = window.word.createPresence({ presence, snapshot: () => ({ version: 'v1' }) });
    const alone = { version: 'v1', collaborators: [] };
    const together = { version: 'v1', collaborators: [{ name: 'Peer' }] };
    for (const [peer, count] of [[alone, 0], [together, 1], [together, 1], [alone, 0], [together, 1]]) {
        channel.heartbeat(peer);
        assert.equal(mutations.size, count);
        assert.equal(sizes.size, count);
    }
    channel.pause();
    assert.equal(mutations.size, 0);
    assert.equal(sizes.size, 0);
});
