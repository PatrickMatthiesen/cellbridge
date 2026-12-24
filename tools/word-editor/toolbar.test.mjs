import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';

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

    const [left, right] = [...toolbar.querySelectorAll('.editor-strip-scroll')];
    return {
        window, document, strip, editor, skip, left, right,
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

for (const [name, triggerSelector, panelId] of [
    ['Workbook', '#structure', 'row-column-tools'],
    ['Slides', '#table-tools-button', 'table-tools'],
]) {
    test(name + ' opens and dismisses tool panels by keyboard and pointer', async t => {
        const { window, document, editor, strip, panel, key } = await openEditor(t, name);
        const trigger = strip.querySelector(triggerSelector);
        assert.equal(trigger.getAttribute('aria-controls'), panelId);
        const tools = panel(trigger);
        assert.equal(tools.hidden, true);
        assert.equal(trigger.getAttribute('aria-expanded'), 'false');

        editor.focus();
        trigger.focus();
        assert.equal(key(trigger, 'ArrowDown').defaultPrevented, true);
        assert.equal(tools.hidden, false);
        assert.equal(trigger.getAttribute('aria-expanded'), 'true');
        assert.ok(tools.contains(document.activeElement));

        assert.equal(key(document.activeElement, 'Escape').defaultPrevented, true);
        assert.equal(tools.hidden, true);
        assert.equal(trigger.getAttribute('aria-expanded'), 'false');
        assert.equal(document.activeElement, trigger);

        assert.equal(key(trigger, 'Escape').defaultPrevented, true);
        assert.equal(document.activeElement, editor);

        trigger.click();
        assert.equal(tools.hidden, false);
        trigger.click();
        assert.equal(tools.hidden, true);
        assert.equal(document.activeElement, trigger);

        trigger.click();
        editor.dispatchEvent(new window.Event('pointerdown', { bubbles: true }));
        assert.equal(tools.hidden, true);

        trigger.click();
        assert.equal(tools.hidden, false);

        trigger.disabled = true;
        await Promise.resolve();
        assert.equal(tools.hidden, true);
        assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    });
}

test('narrow toolstrip shows scroll buttons, preserves formula focus and reveals focused tools', async t => {
    const { window, document, strip, left, right, key, resize } = await openEditor(t, 'Workbook', {
        width: 390, stripWidth: 300, scrollWidth: 700,
    });
    assert.equal(left.hidden, false);
    assert.equal(right.hidden, false);
    assert.equal(left.getAttribute('aria-label'), 'Scroll tools left');
    assert.equal(right.getAttribute('aria-label'), 'Scroll tools right');
    assert.equal(left.getAttribute('aria-disabled'), 'true');
    assert.equal(right.getAttribute('aria-disabled'), 'false');

    const formula = document.querySelector('#value');
    formula.disabled = false;
    formula.value = '=SUM(A1:';
    formula.focus();
    formula.setSelectionRange(5, 7);
    assert.equal(right.dispatchEvent(new window.MouseEvent('mousedown', {
        bubbles: true, cancelable: true, button: 0,
    })), false);
    right.click();
    assert.ok(strip.scrollLeft > 0);
    assert.equal(document.activeElement, formula);
    assert.equal(formula.selectionStart, 5);
    assert.equal(formula.selectionEnd, 7);
    assert.equal(left.getAttribute('aria-disabled'), 'false');

    right.focus();
    for (let click = 0; click < 5; click++) right.click();
    assert.equal(strip.scrollLeft, strip.scrollWidth - strip.clientWidth);
    assert.equal(right.getAttribute('aria-disabled'), 'true');

    left.click();
    assert.equal(right.getAttribute('aria-disabled'), 'false');

    const sortAsc = strip.querySelector('#sort-ascending');
    const sortDesc = strip.querySelector('#sort-descending');
    for (const [control, start, width] of [[sortAsc, 280, 32], [sortDesc, 330, 32]]) {
        control.getBoundingClientRect = () => new window.DOMRect(32 + start - strip.scrollLeft, 44, width, 32);
    }
    strip.scrollLeft = 40;
    sortDesc.dispatchEvent(new window.Event('pointerdown', { bubbles: true }));
    sortDesc.focus();
    assert.equal(strip.scrollLeft, 40);
    sortDesc.click();
    assert.equal(strip.scrollLeft, 40);

    sortAsc.focus();
    sortDesc.focus();
    assert.equal(strip.scrollLeft, 62);
    strip.scrollLeft = 0;
    key(sortDesc, 'ArrowDown');
    assert.equal(strip.scrollLeft, 62);

    right.focus();
    resize(781, 781, 781);
    assert.equal(left.hidden, true);
    assert.equal(right.hidden, true);
    assert.ok(strip.contains(document.activeElement));

    formula.focus();
    assert.equal(key(formula, 'F10', { altKey: true }).defaultPrevented, true);
    assert.ok(strip.contains(document.activeElement));
    key(document.activeElement, 'Escape');
    assert.equal(document.activeElement, formula);
});
