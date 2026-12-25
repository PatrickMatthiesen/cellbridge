import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';
import { readAsset } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const script = await readFile(new URL('editor-toolbar.js', assets), 'utf8');

async function openEditor(t, name, { width = 1280, stripWidth = 320, scrollWidth = 320 } = {}) {
    const markup = await readFile(new URL(name + '.html', assets), 'utf8');
    const { window } = new JSDOM(markup, { url: 'https://cellbridge.test/editor', runScripts: 'outside-only' });
    t.after(() => window.close());
    const { document } = window;

    const toolbar = document.querySelector('.editor-toolbar[data-editor]');
    const strip = toolbar.querySelector(':scope > .editor-toolstrip');
    const size = { stripWidth, scrollWidth };
    let scrollLeft = 0;
    const scrollLimit = () => Math.max(0, strip.scrollWidth - strip.clientWidth);
    Object.defineProperty(toolbar, 'clientWidth', { configurable: true, get: () => width });
    Object.defineProperties(strip, {
        clientWidth: { configurable: true, get: () => size.stripWidth },
        scrollWidth: { configurable: true, get: () => Math.max(strip.clientWidth, size.scrollWidth) },
        scrollLeft: {
            configurable: true,
            get: () => Math.min(scrollLeft, scrollLimit()),
            set: value => {
                scrollLeft = Math.max(0, Math.min(value, scrollLimit()));
                strip.dispatchEvent(new window.Event('scroll'));
            },
        },
    });
    window.Element.prototype.getClientRects = function () {
        if (!this.isConnected || this.closest('[hidden], [inert]')) return [];
        return [new window.DOMRect(0, 0, 32, 32)];
    };
    window.Element.prototype.getBoundingClientRect = function () {
        if (!this.isConnected || this.closest('[hidden], [inert]')) return new window.DOMRect(0, 0, 0, 0);
        if (this === strip) return new window.DOMRect(32, 40, strip.clientWidth, 40);
        return new window.DOMRect(32, 44, 32, 32);
    };

    const skip = document.querySelector('.editor-skip');
    let editor = document.querySelector(skip.hash);
    if (skip.dataset.editorFocus) {
        const view = document.createElement('div');
        view.className = 'ProseMirror';
        view.tabIndex = 0;
        editor.append(view);
        editor.closest('[hidden]').hidden = false;
        editor = view;
    } else {
        editor.hidden = false;
    }

    for (const control of toolbar.querySelectorAll('button, input, select')) control.disabled = false;

    window.eval(script);

    const overflow = toolbar.querySelector('.editor-overflow-trigger');
    return {
        window, document, strip, editor, skip, overflow,
        panel: trigger => document.getElementById(trigger.getAttribute('aria-controls')),
        key(target, key, options) {
            const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...options });
            target.dispatchEvent(event);
            return event;
        },
        resize(nextWidth, nextStripWidth = size.stripWidth, nextScrollWidth = size.scrollWidth) {
            width = nextWidth;
            size.stripWidth = nextStripWidth;
            size.scrollWidth = nextScrollWidth;
            window.dispatchEvent(new window.Event('resize'));
        },
    };
}

for (const name of ['Word', 'Workbook', 'Slides']) {
    test(name + ' skip link, Alt+F10 and Escape move focus between the editor and toolbar', async t => {
        const { document, strip, editor, skip, key } = await openEditor(t, name);
        skip.focus();
        skip.click();
        assert.equal(document.activeElement, editor);
        assert.equal(document.location.hash, '');

        let focusedAtTarget;
        editor.addEventListener('keydown', () => { focusedAtTarget = document.activeElement; }, { once: true });
        assert.equal(key(editor, 'F10', { altKey: true }).defaultPrevented, true);
        assert.equal(focusedAtTarget, editor);
        assert.ok(strip.contains(document.activeElement));

        let bubbled = false;
        document.addEventListener('keydown', () => { bubbled = true; }, { once: true });
        key(document.activeElement, 'ArrowRight');
        assert.equal(bubbled, false);

        assert.equal(key(document.activeElement, 'Escape').defaultPrevented, true);
        assert.equal(document.activeElement, editor);

        editor.addEventListener('keydown', event => event.preventDefault(), { once: true });
        key(editor, 'F10', { altKey: true });
        assert.equal(document.activeElement, editor);
    });
}

test('shared docked side panel opens, switches exclusively, auto-hides restored content without onClose and closes on Escape', async t => {
    const { window, document, editor, key } = await openEditor(t, 'Workbook');
    window.eval(await readFile(new URL('editor-sidepanel.js', assets), 'utf8'));
    const first = document.getElementById('format-tools');
    const second = document.getElementById('worksheet-help');
    assert.equal(first.hidden, true);
    assert.equal(second.hidden, true);
    const firstParent = first.parentNode;

    assert.equal(window.CellBridgeSidePanel.open({
        id: 'sheets-format',
        title: 'Format & borders',
        content: first,
        restoreFocus: editor,
    }), true);
    assert.equal(document.body.dataset.sidePanel, 'sheets-format');
    assert.equal(first.hidden, false);

    assert.equal(window.CellBridgeSidePanel.open({
        id: 'sheets-help',
        title: 'Worksheet help',
        content: second,
        restoreFocus: editor,
    }), true);
    // Restoring first content must automatically hide it even without an onClose callback.
    assert.equal(first.hidden, true);
    assert.equal(first.parentNode, firstParent);
    assert.equal(document.body.dataset.sidePanel, 'sheets-help');
    assert.equal(second.hidden, false);

    assert.equal(key(document.activeElement, 'Escape').defaultPrevented, true);
    assert.equal(second.hidden, true);
    assert.equal(document.body.dataset.sidePanel, undefined);
    assert.equal(document.activeElement, editor);

    // Refusing to close a dirty active side panel must prevent CellBridgePanel.open from opening a second dialog.
    window.eval(await readAsset('editor-session.js'));
    assert.equal(window.CellBridgeSidePanel.open({
        id: 'dirty-inspector',
        title: 'Dirty Inspector',
        content: first,
        canClose: () => false,
    }), true);
    const secondDialog = document.getElementById('filter-dialog');
    assert.equal(window.CellBridgePanel.open(secondDialog, editor, { docked: true, id: 'sheets-filter', title: 'Filter view' }), false);
    assert.equal(secondDialog.open, false);
    assert.equal(window.CellBridgeSidePanel.activeId, 'dirty-inspector');
    window.CellBridgeSidePanel.close({ force: true });
});

test('slim menubar supports hover-glide, arrow navigation, blocks outside editor keys, preserves focus and syncs with Command Palette', async t => {
    const { window, document, editor, key } = await openEditor(t, 'Word');
    window.eval(await readFile(new URL('editor-menu.js', assets), 'utf8'));
    window.eval(await readFile(new URL('editor-menubar.js', assets), 'utf8'));
    window.eval(await readFile(new URL('editor-commands.js', assets), 'utf8'));
    let ran = '';
    window.CellBridgeMenubar.register([
        { id: 'file', label: 'File', items: [{ id: 'menu-custom-export', label: 'Export bundle', shortcut: 'Control+e', run: () => { ran = 'export'; } }] },
        { id: 'view', label: 'View', items: [{ id: 'menu-toggle-grid', label: 'Toggle guides', checked: false, run: () => { ran = 'guides'; } }] },
    ]);
    const fileBtn = document.getElementById('menubar-file');
    const viewBtn = document.getElementById('menubar-view');
    assert.equal(fileBtn.getAttribute('role'), 'menuitem');
    editor.focus();
    assert.equal(fileBtn.dispatchEvent(new window.MouseEvent('mousedown', { bubbles: true, cancelable: true, button: 0 })), false);
    assert.equal(document.activeElement, editor);
    fileBtn.click();
    assert.equal(fileBtn.getAttribute('aria-expanded'), 'true');

    // Mouse-opened menus intercept Delete, Enter, Space, shortcuts and ArrowDown before they reach the editor.
    let editorLeaked = 0;
    editor.addEventListener('keydown', () => { editorLeaked++; });
    assert.equal(key(editor, 'Delete').defaultPrevented, true);
    assert.equal(key(editor, 'Enter').defaultPrevented, true);
    assert.equal(key(editor, ' ').defaultPrevented, true);
    assert.equal(key(editor, 'b', { ctrlKey: true }).defaultPrevented, true);
    assert.equal(key(editor, 'ArrowDown', { ctrlKey: true }).defaultPrevented, true);
    assert.equal(editorLeaked, 0);
    assert.equal(key(editor, 'ArrowDown').defaultPrevented, true);
    assert.equal(editorLeaked, 0);
    const firstItem = document.querySelector('[role="menu"] [role="menuitem"]');
    assert.equal(document.activeElement, firstItem);

    // ArrowRight switches cleanly to the adjacent menu.
    assert.equal(key(firstItem, 'ArrowRight').defaultPrevented, true);
    assert.equal(fileBtn.getAttribute('aria-expanded'), 'false');
    assert.equal(viewBtn.getAttribute('aria-expanded'), 'true');
    const toggleItem = document.querySelector('[role="menu"] [role="menuitemcheckbox"]');
    assert.equal(toggleItem.getAttribute('aria-checked'), 'false');

    // Running a menu command that sets no focus destination restores focus instead of dropping to body.
    toggleItem.click();
    assert.equal(ran, 'guides');
    assert.notEqual(document.activeElement, document.body);
    assert.equal(document.activeElement, editor);

    // Keyboard open -> hover adjacent menu -> Escape keeps focus on the menubar instead of dropping to body.
    fileBtn.focus();
    assert.equal(key(fileBtn, 'ArrowDown').defaultPrevented, true);
    viewBtn.dispatchEvent(new window.Event('pointerenter', { bubbles: true }));
    assert.equal(fileBtn.getAttribute('aria-expanded'), 'false');
    assert.equal(viewBtn.getAttribute('aria-expanded'), 'true');
    assert.notEqual(document.activeElement, document.body);
    key(document.activeElement, 'Escape');
    assert.equal(viewBtn.getAttribute('aria-expanded'), 'false');
    assert.equal(document.activeElement, viewBtn);

    // Command Palette includes menubar-registered commands and closes cleanly before teardown.
    document.querySelector('.editor-command-trigger').click();
    const search = document.querySelector('.editor-command-input');
    search.value = 'Export bundle';
    search.dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.match(document.querySelector('#editor-command-results').textContent, /Export bundle/);
    key(search, 'Escape');
});

test('narrow toolstrip shows overflow button, preserves formula focus and hides overflow on desktop', async t => {
    const { window, document, strip, overflow, key, resize } = await openEditor(t, 'Workbook', {
        width: 390, stripWidth: 300, scrollWidth: 700,
    });
    assert.ok(overflow);
    assert.equal(overflow.hidden, false);
    assert.equal(overflow.getAttribute('aria-label'), 'More tools');

    const formula = document.querySelector('#value');
    formula.disabled = false;
    formula.value = '=SUM(A1:';
    formula.focus();
    formula.setSelectionRange(5, 7);
    assert.equal(overflow.dispatchEvent(new window.MouseEvent('mousedown', {
        bubbles: true, cancelable: true, button: 0,
    })), false);
    assert.equal(document.activeElement, formula);
    assert.equal(formula.selectionStart, 5);
    assert.equal(formula.selectionEnd, 7);

    resize(1280, 1280, 1280);
    assert.equal(overflow.hidden, true);

    formula.focus();
    assert.equal(key(formula, 'F10', { altKey: true }).defaultPrevented, true);
    assert.ok(strip.contains(document.activeElement));
    key(document.activeElement, 'Escape');
    assert.equal(document.activeElement, formula);
});
