import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';
import { assertSameNode, assertSameNodeSet, closeAfterTest, readAsset } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const script = await readAsset('editor-session.js');
const css = await readFile(new URL('editor-toolbar.css', assets), 'utf8');

function setup(t) {
    const { window } = new JSDOM(`<style>${css}</style><button>Insert</button><button>Outside</button>
        <dialog><input autofocus></dialog><dialog><input></dialog>`, { runScripts: 'outside-only' });
    closeAfterTest(t, window);
    const { document } = window;
    const [anchor, outside] = document.querySelectorAll('button');
    const [dialog, recovery] = document.querySelectorAll('dialog');
    const field = dialog.firstElementChild;
    const rect = new window.DOMRect(80, 60, 50, 30);
    const size = new window.DOMRect(0, 0, 240, 180);
    anchor.getBoundingClientRect = () => rect;
    dialog.getBoundingClientRect = () => new window.DOMRect(0, 0,
        Math.min(size.width, parseFloat(dialog.style.maxWidth)), Math.min(size.height, parseFloat(dialog.style.maxHeight)));
    Object.assign(window, { innerWidth: 800, innerHeight: 600 });
    window.eval(script);
    const api = window.CellBridgePanel;
    const position = () => [dialog.style.left, dialog.style.top];
    const pointer = target => target.dispatchEvent(new window.Event('pointerdown', { bubbles: true, cancelable: true }));
    const escape = target => target.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'Escape', bubbles: true, cancelable: true,
    }));
    return { window, api, anchor, outside, dialog, recovery, field, rect, size, position, pointer, escape };
}

test('panels keep focus on the trigger until the editor moves it and follow the trigger and form size', t => {
    const { window, api, anchor, dialog, recovery, rect, size, position } = setup(t);
    const observed = new Set();
    let resize;
    window.ResizeObserver = class {
        constructor(callback) { resize = callback; }
        observe(target) { observed.add(target); }
        disconnect() { observed.clear(); }
    };
    anchor.focus();
    dialog.show = dialog.showModal = () => assert.fail('Default dialog focus would scroll the document');
    dialog.style.left = '9px';
    api.open(dialog, anchor);
    assert.equal(dialog.open, true);
    assertSameNode(window.document.activeElement, anchor);
    assert.equal(window.getComputedStyle(dialog).position, 'fixed');
    assert.equal(window.getComputedStyle(dialog).overflow, 'auto');
    assert.equal(recovery.hasAttribute('data-editor-panel'), false);
    assertSameNodeSet(observed, [dialog, anchor]);
    assert.deepEqual(position(), ['80px', '95px']);
    rect.x = 750;
    rect.y = 510;
    anchor.dispatchEvent(new window.Event('scroll'));
    assert.deepEqual(position(), ['552px', '325px']);
    size.height = 260;
    resize();
    assert.deepEqual(position(), ['552px', '245px']);
    window.innerWidth = 640;
    window.dispatchEvent(new window.Event('resize'));
    assert.deepEqual(position(), ['392px', '245px']);
    dialog.close();
    assert.equal(observed.size, 0);
    assert.equal(dialog.hasAttribute('data-editor-panel'), false);
    window.dispatchEvent(new window.Event('resize'));
    resize();
    assert.deepEqual(position(), ['9px', '']);
    assert.equal(dialog.style.maxWidth + dialog.style.maxHeight, '');
});

test('a toolbar panel keeps the selection visible when space allows and follows it on scroll', t => {
    const { window, api, anchor, dialog, position } = setup(t);
    const selected = new window.DOMRect(200, 125, 100, 40);
    api.open(dialog, anchor, { avoid: () => selected });
    assert.deepEqual(position(), ['80px', '170px']);
    selected.y = 255;
    window.dispatchEvent(new window.Event('scroll'));
    // Placing the panel above this row would cover the trigger.
    assert.deepEqual(position(), ['80px', '300px']);
    selected.y = 100;
    selected.height = 500;
    window.dispatchEvent(new window.Event('scroll'));
    assert.deepEqual(position(), ['305px', '95px']);
    window.innerWidth = 280;
    window.dispatchEvent(new window.Event('resize'));
    assert.deepEqual(position(), ['32px', '95px']);
});

test('object panels flip left, then use vertical space when the phone keyboard narrows the viewport', t => {
    const { window, api, anchor, dialog, rect, size, position } = setup(t);
    const viewport = window.visualViewport = Object.assign(new window.EventTarget(), {
        width: 800, height: 600, offsetLeft: 0, offsetTop: 0,
    });
    api.open(dialog, anchor, { side: 'right' });
    assert.deepEqual(position(), ['135px', '60px']);
    rect.x = 660;
    viewport.dispatchEvent(new window.Event('scroll'));
    assert.deepEqual(position(), ['415px', '60px']);
    rect.x = 80;
    rect.y = 120;
    size.height = 520;
    Object.assign(viewport, { width: 215, height: 310, offsetLeft: 20, offsetTop: 90 });
    viewport.dispatchEvent(new window.Event('resize'));
    assert.deepEqual(position(), ['28px', '155px']);
    assert.equal(dialog.style.maxWidth, '199px');
    assert.equal(dialog.style.maxHeight, '237px');
    viewport.height = 150;
    viewport.dispatchEvent(new window.Event('resize'));
    assert.deepEqual(position(), ['28px', '98px']);
    assert.equal(dialog.style.maxHeight, '134px');
});

test('outside focus and pointer dismissal preserve background interaction through cancel and close', async t => {
    const { window, api, anchor, outside, dialog, field, pointer } = setup(t);
    const events = [];
    dialog.addEventListener('cancel', () => events.push(['cancel', api.redirected(dialog)]));
    for (const dismiss of [() => pointer(outside), () => outside.click(), () => outside.focus()]) {
        api.open(dialog, anchor);
        dialog.addEventListener('close', () => events.push(['close', api.redirected(dialog)]), { once: true });
        field.focus();
        pointer(field);
        assert.equal(dialog.open, true);
        assert.notEqual(dismiss(), false);
        assert.equal(dialog.open, false);
        assert.deepEqual(events.splice(0), [['cancel', true], ['close', true]]);
    }
    assertSameNode(window.document.activeElement, outside);
    await new Promise(resolve => window.setTimeout(resolve, 0));
    assert.equal(api.redirected(dialog), false);
});

test('a dirty draft refuses outside dismissal and Escape respects cancel handlers and modal recovery', t => {
    const { api, anchor, outside, dialog, field, recovery, pointer, escape } = setup(t);
    const events = [];
    let dirty = true;
    api.open(dialog, anchor, { keepOpen: () => dirty });
    dialog.addEventListener('cancel', event => {
        events.push(api.redirected(dialog));
        if (dirty) event.preventDefault();
    });
    assert.equal(pointer(outside), true);
    outside.focus();
    assert.deepEqual(events, []);
    field.focus();
    assert.equal(escape(field), false);
    assert.deepEqual(events, [false]);
    assert.equal(dialog.open, true);
    dirty = false;
    recovery.open = true;
    recovery.firstElementChild.focus();
    pointer(recovery);
    assert.equal(escape(recovery), true);
    assert.deepEqual(events, [false]);
    recovery.open = false;
    dialog.addEventListener('close', () => {
        if (!api.redirected(dialog)) anchor.focus();
    });
    assert.equal(escape(field), false);
    assertSameNode(anchor.ownerDocument.activeElement, anchor);
    assert.deepEqual(events, [false, false]);
    assert.equal(dialog.open, false);
});

test('a cancel handler can veto dismissal or synchronously close and reopen on another side', t => {
    const { api, anchor, outside, dialog, pointer, position } = setup(t);
    api.open(dialog, anchor);
    dialog.addEventListener('cancel', event => event.preventDefault(), { once: true });
    pointer(outside);
    assert.equal(dialog.open, true);
    assert.equal(api.redirected(dialog), false);
    dialog.addEventListener('cancel', () => {
        dialog.close();
        api.open(dialog, anchor, { side: 'right' });
    }, { once: true });
    pointer(outside);
    assert.equal(dialog.open, true);
    assert.equal(api.redirected(dialog), false);
    assert.deepEqual(position(), ['135px', '60px']);
});

test('moving to a new field before the queued close keeps focus there', t => {
    const { window, api, anchor, outside, dialog, field, escape } = setup(t);
    dialog.close = () => { dialog.open = false; };
    api.open(dialog, anchor);
    field.focus();
    escape(field);
    assert.equal(dialog.open, false);
    outside.focus();
    dialog.addEventListener('close', () => {
        if (!api.redirected(dialog)) anchor.focus();
    });
    dialog.dispatchEvent(new window.Event('close'));
    assertSameNode(window.document.activeElement, outside);
});

test('a queued native close from a previous opening leaves the new panel intact', t => {
    const { window, api, anchor, outside, dialog, pointer, position } = setup(t);
    dialog.close = () => { dialog.open = false; };
    api.open(dialog, anchor);
    dialog.close();
    api.open(dialog, anchor, { side: 'right' });
    dialog.dispatchEvent(new window.Event('close'));
    assert.deepEqual(position(), ['135px', '60px']);
    pointer(outside);
    assert.equal(dialog.open, false);
    let redirected;
    dialog.addEventListener('close', () => { redirected = api.redirected(dialog); });
    dialog.dispatchEvent(new window.Event('close'));
    assert.equal(redirected, true);
    assert.deepEqual(position(), ['', '']);
});
