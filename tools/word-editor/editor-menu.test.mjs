import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest } from './test-assets.mjs';

const script = await readFile(new URL('../../src/CellBridge.Editors.AspNetCore/Assets/editor-menu.js', import.meta.url), 'utf8');

function setup(t, { width = 800, height = 600, menuWidth = 224, menuHeight = 120 } = {}) {
    const { window } = new JSDOM('<button id="anchor">Actions</button><button id="outside">Outside</button>', {
        runScripts: 'outside-only',
    });
    closeAfterTest(t, window);
    const { document } = window;
    const anchor = document.querySelector('#anchor');
    const outside = document.querySelector('#outside');
    Object.assign(window, { innerWidth: width, innerHeight: height });
    const rect = window.HTMLElement.prototype.getBoundingClientRect;
    window.HTMLElement.prototype.getBoundingClientRect = function () {
        if (this === anchor) return new window.DOMRect(50, 20, 40, 30);
        if (this.classList.contains('editor-menu')) {
            return new window.DOMRect(0, 0, Math.min(menuWidth, width - 16), Math.min(menuHeight, height - 16));
        }
        return rect.call(this);
    };
    window.eval(script);

    const api = window.CellBridgeMenu;
    return {
        window, document, anchor, outside, api,
        open(options = {}) {
            api.open({ anchor, label: 'Selection actions', items: [{ label: 'Duplicate', run() {} }], ...options });
            return document.querySelector('[role="menu"]');
        },
        key(key, options) {
            const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...options });
            document.activeElement.dispatchEvent(event);
            return event;
        },
    };
}

test('menu names, separators, decorations and disabled commands use safe DOM nodes', t => {
    const { document, api, open, key, anchor } = setup(t);
    const icon = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    icon.setAttribute('aria-label', 'Decorative icon');
    anchor.append(icon);
    const label = '<img src=x onerror=alert(1)>';
    const calls = [];
    const menu = open({ id: 'selection-menu', items: [
        { label: 'Unavailable', disabled: true, run: () => calls.push('disabled') },
        null,
        { label, shortcut: 'Control+D', title: 'Duplicate selection', icon, destructive: true,
            run: () => calls.push(document.activeElement.id) },
    ], onClose: () => calls.push('closed') });
    const [disabled, command] = menu.querySelectorAll('[role="menuitem"]');
    assert.equal(api.isOpen, true);
    assert.equal(menu.id, 'selection-menu');
    assert.equal(menu.getAttribute('aria-label'), 'Selection actions');
    assert.equal(menu.children[1].getAttribute('role'), 'separator');
    assert.equal(command.getAttribute('aria-label'), label);
    assert.equal(command.title, 'Duplicate selection');
    assert.ok(command.classList.contains('editor-menu-destructive'));
    assert.equal(command.querySelector('.editor-menu-text').textContent, label);
    assert.equal(command.getAttribute('aria-keyshortcuts'), 'Control+D');
    assert.ok(command.querySelector('.editor-menu-icon[aria-hidden="true"] svg'));
    assertNoNode(menu.querySelector('img'));
    assertSameNode(icon.parentElement, anchor);

    assertSameNode(document.activeElement, disabled);
    assert.equal(disabled.getAttribute('aria-disabled'), 'true');
    key('Enter');
    disabled.click();
    assert.deepEqual(calls, []);
    assert.equal(api.isOpen, true);

    key('ArrowDown');
    assertSameNode(document.activeElement, command);
    key(' ');
    assert.deepEqual(calls, ['closed', 'anchor']);
    assert.equal(api.isOpen, false);
    assert.equal(menu.isConnected, false);
});

test('gallery rows navigate with arrow keys, Home and End and isolate document shortcuts', t => {
    const { document, api, anchor, open, key } = setup(t);
    const preview = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    const menu = open({ columns: 2, items: Array.from({ length: 8 }, (_, index) => ({
        label: `Layout ${index + 1}`, preview, run() {},
    })) });
    const buttons = [...menu.querySelectorAll('[role="menuitem"]')];
    let editorKeys = 0;
    document.addEventListener('keydown', () => editorKeys++);
    assert.ok(menu.classList.contains('editor-menu-gallery'));
    assert.equal(menu.style.getPropertyValue('--editor-menu-columns'), '2');
    assert.ok(buttons.every(button => button.firstElementChild.matches('.editor-menu-preview[aria-hidden="true"]')));
    assertSameNode(document.activeElement, buttons[0]);
    for (const [pressed, expected] of [['ArrowUp', 6], ['ArrowRight', 7], ['ArrowDown', 1], ['ArrowLeft', 0],
        ['End', 7], ['Home', 0]]) {
        assert.ok(key(pressed).defaultPrevented);
        assertSameNode(document.activeElement, buttons[expected]);
    }
    key('Delete');
    key('s', { ctrlKey: true });
    assert.ok(key('Escape').defaultPrevented);
    assert.equal(editorKeys, 0);
    assert.equal(api.isOpen, false);
    assertSameNode(document.activeElement, anchor);
});

test('Tab continues from the anchor and pointer and focus dismissal leave focus alone', t => {
    const { document, window, anchor, outside, api, open, key } = setup(t);
    for (const shiftKey of [false, true]) {
        open();
        assert.equal(key('Tab', { shiftKey }).defaultPrevented, false);
        assert.equal(api.isOpen, false);
        assertSameNode(document.activeElement, anchor);
    }

    const focus = anchor.focus.bind(anchor);
    let anchorFocus = 0;
    anchor.focus = (...args) => { anchorFocus++; focus(...args); };
    open();
    outside.dispatchEvent(new window.Event('pointerdown', { bubbles: true }));
    assert.equal(api.isOpen, false);
    open();
    outside.focus();
    assert.equal(api.isOpen, false);
    assertSameNode(document.activeElement, outside);
    assert.equal(anchorFocus, 0);
});

test('a menu button can toggle its own open popup with a second click', t => {
    const { window, document, anchor, api, open } = setup(t);
    anchor.setAttribute('aria-haspopup', 'menu');
    anchor.addEventListener('click', () => {
        if (api.isOpen) api.close(true);
        else open();
    });
    anchor.click();
    const pointerDown = new window.MouseEvent('pointerdown', { bubbles: true, cancelable: true });
    anchor.dispatchEvent(pointerDown);
    assert.ok(pointerDown.defaultPrevented);
    assert.equal(api.isOpen, true);
    anchor.click();
    assert.equal(api.isOpen, false);
    assertSameNode(document.activeElement, anchor);
});

test('inside pointer use and focus loss without an outside target leave the menu open', t => {
    const { document, window, anchor, api, open } = setup(t);
    let runs = 0;
    const menu = open({ items: [{ label: 'Duplicate', run: () => runs++ }] });
    const button = document.activeElement;
    menu.dispatchEvent(new window.MouseEvent('pointerdown', { bubbles: true }));
    button.blur();
    menu.dispatchEvent(new window.Event('scroll'));
    assert.equal(api.isOpen, true);
    button.click();
    assert.equal(runs, 1);
    assertSameNode(document.activeElement, anchor);
});

test('opening uses context-menu coordinates only and fits the viewport', t => {
    const { window, open } = setup(t, { width: 320, height: 240, menuWidth: 320, menuHeight: 400 });
    const items = [{ label: 'One', run() {} }, { label: 'Two', run() {} }];
    const pointer = new window.MouseEvent('contextmenu', { clientX: 310, clientY: 230, cancelable: true });
    const gallery = open({ event: pointer, items, columns: 2 });
    assert.ok(pointer.defaultPrevented);
    assert.equal(gallery.style.maxWidth, '304px');
    assert.equal(gallery.style.maxHeight, '224px');
    assert.equal(gallery.style.left, '8px');
    assert.equal(gallery.style.top, '8px');

    const positioned = setup(t);
    for (const event of [new positioned.window.MouseEvent('click', { clientX: 200, clientY: 130, cancelable: true }),
        new positioned.window.MouseEvent('contextmenu', { cancelable: true }),
        new positioned.window.KeyboardEvent('keydown', { key: 'ContextMenu', cancelable: true })]) {
        const menu = positioned.open({ event });
        assert.ok(event.defaultPrevented);
        assert.equal(menu.style.left, '50px');
        assert.equal(menu.style.top, '54px');
    }
    const context = new positioned.window.MouseEvent('contextmenu', { clientX: 200, clientY: 130 });
    const menu = positioned.open({ event: context });
    assert.equal(menu.style.left, '200px');
    assert.equal(menu.style.top, '130px');
});

test('scrolling a toolbar button into view does not dismiss the menu it just opened', t => {
    const { document, window, anchor, api, open } = setup(t);
    const strip = document.createElement('div');
    strip.className = 'editor-toolstrip';
    document.body.append(strip);
    strip.append(anchor);
    strip.scrollLeft = 120;
    open();
    document.dispatchEvent(new window.Event('scroll'));
    strip.dispatchEvent(new window.Event('scroll'));
    assert.equal(api.isOpen, true);
    strip.scrollLeft = 240;
    strip.dispatchEvent(new window.Event('scroll'));
    assert.equal(api.isOpen, false);
    open();
    window.scrollY = 60;
    document.dispatchEvent(new window.Event('scroll'));
    assert.equal(api.isOpen, false);
});

test('resize, anchor scroll, detachment and replacement clean up the active menu once', async t => {
    const { document, window, anchor, outside, api, open } = setup(t);
    let closed = 0;
    const onClose = () => closed++;
    const menu = open({ onClose });
    menu.dispatchEvent(new window.Event('scroll'));
    assert.equal(api.isOpen, true);
    outside.dispatchEvent(new window.Event('scroll'));
    assert.equal(api.isOpen, true);
    anchor.parentElement.dispatchEvent(new window.Event('scroll'));
    assert.equal(api.isOpen, false);
    open({ onClose });
    window.dispatchEvent(new window.Event('resize'));
    assert.equal(api.isOpen, false);

    open({ onClose });
    const replacement = open({ onClose });
    assert.equal(document.querySelectorAll('.editor-menu').length, 1);
    anchor.remove();
    assert.equal(api.isOpen, false);
    await Promise.resolve();
    assert.equal(replacement.isConnected, false);
    open({ onClose });
    api.close(true);
    assert.equal(closed, 4);
    assertNoNode(document.querySelector('.editor-menu'));
});

test('a command can restore a non-tabbable context anchor before opening a dialog', t => {
    const { document, open, key } = setup(t);
    const anchor = document.createElement('div');
    document.body.append(anchor);
    const dialog = document.createElement('dialog');
    const field = document.createElement('input');
    dialog.append(field);
    document.body.append(dialog);
    let focusBeforeCommand;
    open({ anchor, items: [{ label: 'Edit', run() {
        focusBeforeCommand = document.activeElement;
        dialog.open = true;
        field.focus();
    } }] });
    key('Enter');
    assertSameNode(focusBeforeCommand, anchor);
    assertSameNode(document.activeElement, field);
    dialog.open = false;
    anchor.focus();
    assertSameNode(document.activeElement, anchor);
    assert.equal(anchor.tabIndex, -1);
});
