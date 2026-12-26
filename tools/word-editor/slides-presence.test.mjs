import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [html, ...scripts] = await Promise.all(['Slides.html', 'editor-toolbar.js', 'editor-colors.js', 'slides.js'].map(readAsset));

async function open(t, canEdit = true) {
    const { window } = new JSDOM(html, { url: 'https://cellbridge.test/slides', runScripts: 'outside-only' });
    closeAfterTest(t, window);
    const { document } = window;
    const get = selector => document.querySelector(selector);
    window.TextEncoder = TextEncoder;
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    let presence, saves = 0;
    window.CellBridgeSession = () => ({
        collaborate(options) { presence = options.presence; },
        changed() {}, setDraftDirty() {}, flush() { saves++; },
    });
    const shape = { id: 33, x: 0, y: 0, width: 100, height: 45, fontSize: 12, paragraphs: [{ text: 'Example', readOnly: false }] };
    const table = { ...shape, id: 92, y: 50, paragraphs: [], table: {
        canEdit: true, columns: [30, 30, 40], rows: [{ height: 45, cells: [
            { column: 0, colSpan: 2, rowSpan: 1, text: 'Merged' },
            { column: 2, colSpan: 1, rowSpan: 1, text: 'Private cell text' },
        ] }],
    } };
    window.fetch = async () => Response.json({
        name: 'Deck', version: 'v1', csrfToken: 'csrf', presenceScope: 'scope', canEdit,
        deck: { width: 160, height: 100, slides: [256, 257].map(slideId =>
            ({ slideId, shapes: [shape, table], notes: { text: 'Private notes' } })) },
    });
    window.Element.prototype.getBoundingClientRect = function () {
        return this.matches('.stage') ? new window.DOMRect(80, 90, 500, 300) : new window.DOMRect(100, 100, 400, 200);
    };
    Object.defineProperties(get('.stage'), { clientWidth: { value: 500 }, clientHeight: { value: 300 } });
    window.Range.prototype.getClientRects = function () {
        return [new window.DOMRect(100 + this.startOffset * 10, 112, (this.endOffset - this.startOffset) * 10, 24)];
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.ok(presence, get('#message').textContent);
    t.after(() => assert.equal(saves, 0));
    return { window, document, get, presence };
}

test('Slides measures backward selections without changing focus, selection or the canvas', async t => {
    const { document, get, presence } = await open(t);
    const field = get('#canvas textarea');
    field.focus();
    field.setSelectionRange(2, 6, 'backward');
    field.scrollLeft = 5;
    const location = { slide: 0, shape: 0, paragraph: 0, anchor: 6, head: 2 };
    assert.deepEqual({ ...presence.read() }, location);
    assert.equal(presence.describe(location), 'Slide 1 · Text box 1');
    const before = get('#canvas').innerHTML;
    const markers = presence.markers(location);
    assert.deepEqual(Array.from(markers, marker => marker.kind), ['caret', 'selection']);
    assert.equal(markers[0].rect.left, 115);
    assert.equal(markers[1].rect.right, 155);
    assert.equal(markers[1].label, false);
    assert.deepEqual({ ...markers[0].clip }, { left: 100, top: 100, right: 500, bottom: 300 });
    assert.equal(presence.jump({ ...location, head: 4 }), true);
    assert.deepEqual({ ...presence.read() }, location);
    assertSameNode(document.activeElement, field);
    assert.equal(get('#canvas').innerHTML, before);
});

test('Slides measures unsaved text at the current zoom and preserves it across jumps', async t => {
    const { window, get, presence } = await open(t);
    const field = get('#canvas textarea');
    field.focus();
    field.value = 'First\n' + field.value;
    field.dispatchEvent(new window.Event('input', { bubbles: true }));
    field.setSelectionRange(8, 12);
    const location = { slide: 0, shape: 0, paragraph: 0, anchor: 2, head: 6 };
    assert.deepEqual({ ...presence.read() }, location);
    let scale = 1;
    window.Range.prototype.getClientRects = function () {
        assert.equal(this.startContainer.data, field.value + '\u200b');
        return [new window.DOMRect(100 + (this.startOffset - 6) * 10 * scale, 100 + 24 * scale,
            (this.endOffset - this.startOffset) * 10 * scale, 24 * scale)];
    };
    assert.equal(presence.markers(location)[0].rect.left, 160);
    scale = 2;
    assert.equal(presence.markers(location)[0].rect.left, 220);
    assert.equal(presence.jump({ slide: 1 }), true);
    assert.equal(presence.jump({ slide: 0 }), true);
    assert.equal(get('#canvas textarea').value, field.value);
});

test('Slides exchanges saved caret positions between peers with longer and shorter drafts', async t => {
    const sender = await open(t);
    const peer = await open(t);
    const draft = (editor, value) => {
        const field = editor.get('#canvas textarea');
        field.focus();
        field.value = value;
        field.dispatchEvent(new editor.window.Event('input', { bubbles: true }));
        field.setSelectionRange(value.length, value.length);
    };
    draft(sender, 'Examplexx');
    const caret = sender.presence.read();
    assert.deepEqual({ ...caret }, { slide: 0, shape: 0, paragraph: 0, anchor: 7, head: 7 });
    assert.equal(peer.presence.markers(caret)[0].rect.left, 170);
    draft(peer, 'Exple');
    assert.equal(peer.presence.markers(caret)[0].rect.left, 150);
    assert.equal(peer.presence.jump(caret), true);
    assert.equal(peer.get('#canvas textarea').value, 'Exple');
    assert.equal(peer.presence.describe({ ...caret, head: 8 }), '');
});

test('Slides follows object and cell selection and keeps cell drafts intact', async t => {
    const { get, presence } = await open(t);
    let notifications = 0;
    const stop = presence.observe(() => notifications++);
    get('#canvas .shape').click();
    assert.deepEqual({ ...presence.read() }, { slide: 0, shape: 0 });
    const cell = get('#canvas td:last-child');
    cell.click();
    await setImmediate();
    assert.ok(notifications);
    stop();
    const location = { slide: 0, shape: 1, row: 0, column: 2 };
    assert.deepEqual({ ...presence.read() }, location);
    assert.equal(presence.describe(location), 'Slide 1 · Table, C1');
    cell.getBoundingClientRect = () => ({ left: 300, top: 250, right: 320, bottom: 280 });
    assert.equal(presence.markers(location)[0].rect.left, 300);
    get('#table-edit-cell').click();
    const field = get('#cell-text');
    field.value = 'Draft';
    assert.match(presence.jump({ slide: 1 }), /Finish/);
    assertSameNode(get('#cell-text'), field);
    assert.equal(field.value, 'Draft');
});

test('Slides reveals a peer once in read-only mode and uses logical merged columns', async t => {
    const { get, presence, window, document } = await open(t, false);
    const location = { slide: 1, shape: 1, row: 0, column: 2 };
    assertNoNode(get('#canvas textarea'));
    assert.equal(presence.markers(location)[0].clip.top, get('#thumbnails').getBoundingClientRect().top);
    assert.equal(presence.jump(location), true);
    const stage = get('.stage');
    const cell = get('#canvas td:last-child');
    cell.getBoundingClientRect = () => new window.DOMRect(300, 450 - stage.scrollTop, 60, 30);
    assert.equal(presence.jump(location), true);
    assert.equal(stage.scrollTop, 225);
    assert.equal(presence.markers(location)[0].rect.top, 225);
    const cellText = cell.firstElementChild.firstChild;
    document.getSelection().setBaseAndExtent(cellText, 0, cellText, 4);
    assert.deepEqual({ ...presence.read() }, location);
    const node = get('#canvas p').firstChild;
    document.getSelection().setBaseAndExtent(node, 1, node, 4);
    assert.deepEqual({ ...presence.read() }, { slide: 1, shape: 0, paragraph: 0, anchor: 1, head: 4 });
    assert.equal(presence.markers(presence.read())[0].rect.left, 140);
    get('#previous').click();
    presence.markers(location);
    assert.deepEqual({ ...presence.read() }, { slide: 0 });
});

test('Slides hides speaker notes and presenter locations and rejects stale or malformed targets', async t => {
    const { get, presence } = await open(t);
    get('#canvas textarea').focus();
    get('#notes-toggle').click();
    assert.deepEqual({ ...presence.read() }, { slide: 0 });
    for (const bad of [null, {}, { slide: 2 }, { slide: -1 }, { slide: '1' }, { slide: 1, shape: 0.5 },
        { slide: 1, shape: 1, row: 0, column: 1 }, { slide: 1, shape: 1, row: 0 },
        { slide: 1, shape: 0, paragraph: 1 }, { slide: 1, shape: 0, paragraph: 0, anchor: 0, head: 10 },
        { slide: 1, shape: 0, paragraph: 0, head: 4 }, { slide: 1, anchor: 0, head: 0 }]) {
        assert.equal(presence.describe(bad), '');
        assert.equal(presence.markers(bad).length, 0);
        assert.equal(typeof presence.jump(bad), 'string');
    }
    assert.equal(presence.read().slide, 0);
    get('#present').click();
    assert.equal(presence.read(), null);
    assert.equal(presence.markers({ slide: 0 }).length, 0);
    assert.equal(typeof presence.jump({ slide: 1 }), 'string');
});
