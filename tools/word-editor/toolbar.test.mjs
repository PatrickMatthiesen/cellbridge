import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, assertSameNodes, closeAfterTest, readAsset } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const script = await readFile(new URL('editor-toolbar.js', assets), 'utf8');
const icons = await readFile(new URL('editor-icons.js', assets), 'utf8');

async function openEditor(t, name, { width = 1280, stripWidth = 320, scrollWidth = 320, preferences, user = 'Maria' } = {}) {
    const markup = await readFile(new URL(name + '.html', assets), 'utf8');
    const { window } = new JSDOM(markup, { url: 'https://cellbridge.test/editor', runScripts: 'outside-only' });
    closeAfterTest(t, window);
    const { document } = window;
    window.innerWidth = width;
    document.body.dataset.editorUser = user;
    const system = new window.EventTarget();
    system.matches = false;
    window.matchMedia = () => system;
    for (const [key, value] of Object.entries(preferences ?? {})) window.localStorage.setItem(key, value);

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

    window.eval(icons);
    window.eval(script);

    const [left, right] = [...toolbar.querySelectorAll('.editor-strip-scroll')];
    return {
        window, document, strip, editor, skip, left, right, toolbar, system, ribbon: window.CellBridgeRibbon,
        panel: trigger => document.getElementById(trigger.getAttribute('aria-controls')),
        key(target, key, options) {
            const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...options });
            target.dispatchEvent(event);
            return event;
        },
        resize(nextWidth, nextStripWidth = size.stripWidth, nextScrollWidth = size.scrollWidth) {
            window.innerWidth = width = nextWidth;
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
        assertSameNode(document.activeElement, editor);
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
        assertSameNode(document.activeElement, editor);

        editor.addEventListener('keydown', event => event.preventDefault(), { once: true });
        key(editor, 'F10', { altKey: true });
        assertSameNode(document.activeElement, editor);
    });
}

for (const [name, triggerSelector, panelId] of [
    ['Workbook', '#structure', 'row-column-tools'],
    ['Slides', '#table-tools-button', 'table-tools'],
]) {
    test(name + ' opens and dismisses tool panels by keyboard and pointer', async t => {
        const { window, document, editor, strip, panel, key, ribbon } = await openEditor(t, name);
        if (name === 'Slides') {
            ribbon.context('table', true);
            ribbon.select('Table');
        }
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
        assertSameNode(document.activeElement, trigger);

        assert.equal(key(trigger, 'Escape').defaultPrevented, true);
        assertSameNode(document.activeElement, editor);

        trigger.click();
        assert.equal(tools.hidden, false);
        trigger.click();
        assert.equal(tools.hidden, true);
        assertSameNode(document.activeElement, trigger);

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
    assertSameNode(document.activeElement, formula);
    assert.equal(formula.selectionStart, 5);
    assert.equal(formula.selectionEnd, 7);
    assert.equal(left.getAttribute('aria-disabled'), 'false');

    right.focus();
    for (let click = 0; click < 5; click++) right.click();
    assert.equal(strip.scrollLeft, strip.scrollWidth - strip.clientWidth);
    assert.equal(right.getAttribute('aria-disabled'), 'true');

    left.click();
    assert.equal(right.getAttribute('aria-disabled'), 'false');

    window.CellBridgeRibbon.select('Data');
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
    assertSameNode(document.activeElement, formula);
});

test('tabs use roving focus, reveal the selection on resize and restore Home when a context disappears', async t => {
    const { document, editor, key, ribbon, toolbar, window, resize } = await openEditor(t, 'Slides');
    const tabs = [...toolbar.querySelectorAll('[role=tab]')];
    const current = () => toolbar.querySelector('[role=tab][aria-selected=true]');
    const panel = tab => document.getElementById(tab.getAttribute('aria-controls'));
    const table = tabs.find(tab => tab.textContent === 'Table');
    assert.equal(current().textContent, 'Home');
    assert.ok(table.hidden);
    assert.equal(ribbon.select('Table'), false);
    assert.equal(ribbon.select('Missing'), false);

    editor.focus();
    current().focus();
    assert.ok(key(current(), 'ArrowRight').defaultPrevented);
    assert.equal(current().textContent, 'Insert');
    assertSameNode(document.activeElement, current());
    key(current(), 'End');
    assert.equal(current().textContent, 'View');
    key(current(), 'ArrowRight');
    assert.equal(current().textContent, 'Home');
    ribbon.context('table', true);
    assert.ok(!table.hidden);
    assert.equal(current().textContent, 'Home');
    key(current(), 'End');
    assert.equal(current(), table);
    assert.deepEqual(tabs.filter(tab => tab.tabIndex === 0), [table]);
    assert.deepEqual(tabs.filter(tab => !panel(tab).hidden), [table]);
    assert.equal(panel(table).getAttribute('aria-labelledby'), table.id);
    key(current(), 'ArrowDown');
    assert.ok(panel(table).contains(document.activeElement));
    const list = table.parentElement;
    Object.defineProperties(list, { clientWidth: { value: 260 }, scrollWidth: { value: 530 } });
    table.getBoundingClientRect = () => new window.DOMRect(480 - list.scrollLeft, 0, 60, 30);
    resize(390);
    assert.ok(table.getBoundingClientRect().right <= list.getBoundingClientRect().left + list.clientWidth);
    ribbon.context('table', false);
    assert.equal(current().textContent, 'Home');
    assertSameNode(document.activeElement, current());
    assert.ok(table.hidden && panel(table).hidden);
    key(current(), 'Escape');
    assertSameNode(document.activeElement, editor);
});

test('layout changes preserve the original controls and never overwrite the desktop choice on mobile', async t => {
    const { document, window, toolbar, resize, key, ribbon } = await openEditor(t, 'Word');
    const layout = document.getElementById('editor-ribbon-layout');
    const primary = document.querySelector('[data-mark=bold]');
    const history = document.querySelector('.editor-history');
    const original = [primary.parentElement, history.parentElement];
    const value = () => toolbar.dataset.ribbonLayout;
    assert.equal(value(), 'classic');
    assert.ok(history.closest('.masthead'));
    assert.equal(primary.querySelectorAll('svg[aria-hidden=true]').length, 1);
    layout.focus();
    key(layout, 'ArrowDown');
    const [classic, single] = toolbar.querySelectorAll('[role=menuitemradio]');
    assertSameNode(document.activeElement, classic);
    assert.equal(classic.getAttribute('aria-checked'), 'true');
    key(classic, 'ArrowDown');
    assertSameNode(document.activeElement, single);
    single.click();
    assert.equal(value(), 'single-line');
    assertSameNode(document.activeElement, layout);
    assert.equal(layout.getAttribute('aria-expanded'), 'false');
    assert.equal(single.getAttribute('aria-checked'), 'true');
    const saved = { ...window.localStorage };
    layout.click();
    assert.ok(layout.getAttribute('aria-expanded') === 'true');
    resize(1023);
    assert.ok(layout.hidden);
    assert.equal(layout.getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, toolbar.querySelector('[role=tab][aria-selected=true]'));
    assert.equal(ribbon.commands.get('ribbon-classic').execute(), false);
    assert.deepEqual({ ...window.localStorage }, saved);
    resize(1024);
    assert.equal(value(), 'single-line');
    assert.ok(!layout.hidden);
    ribbon.select('View');
    toolbar.querySelector('[data-command-ref=ribbon-classic]').click();
    assert.equal(value(), 'classic');
    resize(390);
    assert.equal(value(), 'single-line');
    resize(1280);
    assert.equal(value(), 'classic');
    assertSameNode(document.querySelector('[data-mark=bold]'), primary);
    assertSameNode(document.querySelector('.editor-history'), history);
    assertSameNodes([primary.parentElement, history.parentElement], original);
    const reloaded = await openEditor(t, 'Slides', { preferences: saved });
    const another = await openEditor(t, 'Workbook', { preferences: saved, user: 'Ravi' });
    assert.equal(reloaded.toolbar.dataset.ribbonLayout, 'single-line');
    assert.equal(another.toolbar.dataset.ribbonLayout, 'classic');
});

test('System follows the OS, manual themes persist per user, and paper preview is confined to Word', async t => {
    const { document, window, ribbon, system } = await openEditor(t, 'Word');
    const mode = () => document.body.dataset.editorTheme;
    const background = document.getElementById('switch-background');
    const scheme = dark => {
        system.matches = dark;
        system.dispatchEvent(new window.Event('change'));
    };
    ribbon.select('View');
    assert.equal(mode(), 'light');
    assert.equal(document.getElementById('editor-theme-system').getAttribute('aria-pressed'), 'true');
    assert.ok(background.hidden);
    scheme(true);
    assert.equal(mode(), 'dark');
    assert.equal(document.body.dataset.pageBackground, 'dark');
    assert.ok(!background.hidden);
    background.click();
    assert.equal(document.body.dataset.pageBackground, 'paper');
    assert.equal(background.getAttribute('aria-pressed'), 'true');
    document.getElementById('editor-theme-dark').click();
    scheme(false);
    assert.equal(mode(), 'dark');
    const saved = { ...window.localStorage };
    const reloaded = await openEditor(t, 'Word', { preferences: saved });
    const sheets = await openEditor(t, 'Workbook', { preferences: saved });
    const another = await openEditor(t, 'Word', { preferences: saved, user: 'Ravi' });
    assert.equal(reloaded.document.body.dataset.pageBackground, 'paper');
    assert.equal(sheets.document.body.dataset.editorTheme, 'dark');
    assertNoNode(sheets.document.getElementById('switch-background'));
    assert.equal(sheets.document.body.dataset.pageBackground, undefined);
    assert.equal(another.document.body.dataset.editorTheme, 'light');
    document.getElementById('editor-theme-system').click();
    assert.equal(mode(), 'light');
    assert.ok(background.hidden);
});

test('File keeps the selected tab, uses current metadata and restores the editor after closing help', async t => {
    const { document, window, key, editor, ribbon } = await openEditor(t, 'Word');
    const trigger = document.getElementById('editor-file-button');
    const download = document.getElementById('download-copy');
    const info = document.getElementById('document-info');
    const shortcuts = document.getElementById('keyboard-shortcuts');
    const file = download.closest('.editor-file-menu');
    const dialog = () => document.querySelector('.editor-help-dialog[open]');
    ribbon.select('Insert');
    editor.focus();
    trigger.click();
    assert.equal(trigger.getAttribute('aria-expanded'), 'true');
    assertSameNode(document.activeElement, download);
    key(download, 'End');
    assertSameNode(document.activeElement, shortcuts);
    key(shortcuts, 'Escape');
    assertSameNode(document.activeElement, trigger);
    assert.ok(file.hidden);
    trigger.click();
    editor.dispatchEvent(new window.Event('pointerdown', { bubbles: true }));
    assert.ok(file.hidden);
    document.querySelector('.masthead h1').textContent = 'Report <img>.docx';
    document.getElementById('save-status').textContent = 'Saving…';
    trigger.click();
    info.click();
    assert.ok(file.hidden);
    assert.match(dialog().textContent, /Report <img>.docx/);
    assert.match(dialog().textContent, /Saving…/);
    assertNoNode(dialog().querySelector('img'));
    key(document.activeElement, 'Escape');
    assertSameNode(document.activeElement, editor);
    assert.equal(dialog(), null);
    trigger.click();
    shortcuts.click();
    assert.match(dialog().textContent, /Alt\+F10/);
    assert.match(dialog().textContent, /Ctrl\+B/);
    dialog().querySelector('button').click();
    assertSameNode(document.activeElement, editor);
    assert.equal(document.querySelector('[role=tab][aria-selected=true]').textContent, 'Insert');
});

test('closing File help before editing focuses the canvas, then File if the canvas is unavailable', async t => {
    const { document, editor, key } = await openEditor(t, 'Slides');
    const trigger = document.getElementById('editor-file-button');
    const zoom = document.getElementById('zoom');
    zoom.disabled = false;
    zoom.focus();
    trigger.click();
    document.getElementById('document-info').click();
    key(document.activeElement, 'Escape');
    assertSameNode(document.activeElement, editor);
    editor.hidden = true;
    trigger.click();
    document.getElementById('keyboard-shortcuts').click();
    key(document.activeElement, 'Escape');
    assertSameNode(document.activeElement, trigger);
});

test('secondary placements mirror live state, keep their tab and anchor panels to the visible command', async t => {
    const { document, ribbon, key } = await openEditor(t, 'Slides');
    const primary = document.getElementById('insert-shape');
    const placement = document.querySelector('[data-command-ref=insert-shape]');
    const current = () => document.querySelector('[role=tab][aria-selected=true]').textContent;
    const anchors = [];
    primary.addEventListener('click', () => anchors.push(ribbon.anchor(primary)));
    assert.ok(primary.closest('[role=tabpanel]').hidden);
    assert.equal(placement.querySelector('.editor-label').textContent, 'Shapes');
    assert.equal(placement.querySelectorAll('svg[aria-hidden=true]').length, 1);
    primary.disabled = true;
    placement.click(); // The observer has not run yet. Recheck the primary now.
    assertSameNodes(anchors, []);
    await Promise.resolve();
    assert.ok(placement.disabled);
    primary.disabled = false;
    primary.setAttribute('aria-pressed', 'mixed');
    await Promise.resolve();
    assert.equal(placement.disabled, false);
    assert.equal(placement.getAttribute('aria-pressed'), 'mixed');
    placement.click();
    assertSameNodes(anchors, [placement]);
    assert.equal(current(), 'Home');
    assertSameNode(document.activeElement, placement);
    ribbon.context('shape', true);
    ribbon.select('Shape');
    const reference = document.querySelector('[data-command-ref=text-tools-button]');
    const tools = document.getElementById('text-tools');
    reference.focus();
    key(reference, 'ArrowDown');
    assert.equal(current(), 'Shape');
    assert.equal(tools.hidden, false);
    assert.ok(tools.contains(document.activeElement));
    key(document.activeElement, 'Escape');
    assert.ok(tools.hidden);
    assertSameNode(document.activeElement, reference);
});

test('a direct Table command keeps the narrow strip in place and leaves Table tools closed', async t => {
    const { document, strip, ribbon } = await openEditor(t, 'Slides', { width: 390, scrollWidth: 1050 });
    const placement = document.querySelector('[data-command-ref=tableCommand-columnAfter]');
    const primary = document.querySelector('[data-table-command=columnAfter]');
    const tools = document.getElementById('table-tools');
    ribbon.context('table', true);
    ribbon.select('Table');
    strip.scrollLeft = 400;
    const clicks = [];
    primary.addEventListener('click', () => clicks.push([tools.hidden, strip.scrollLeft]));
    placement.click();
    assert.deepEqual(clicks, [[true, 400]]);
    assert.equal(document.querySelector('[role=tab][aria-selected=true]').textContent, 'Table');
});

test('File and Review share a single version pane and restore focus to the visible command', async t => {
    const { document, window, ribbon, key } = await openEditor(t, 'Workbook', { width: 390 });
    const trigger = document.getElementById('editor-file-button');
    const primary = document.getElementById('version-history');
    const placement = document.querySelector('[data-command-ref=version-history]');
    const calls = [];
    window.fetch = async url => {
        calls.push(url);
        return { ok: false, status: 501 };
    };
    window.eval(await readAsset('editor-version-navigation.js'));
    assert.ok(primary.hidden && placement.hidden);
    document.body.dataset.apiUrl = '/api/document';
    document.dispatchEvent(new window.CustomEvent('editorsession', {
        detail: { loadedVersion: () => 'current', beforeOpen: async () => true }
    }));
    await Promise.resolve();
    assert.ok(!primary.hidden && !placement.hidden);
    assert.equal(placement.getAttribute('aria-controls'), 'editor-versions');
    const pane = document.getElementById('editor-versions');
    Object.defineProperty(pane, 'offsetWidth', { value: window.innerWidth });
    trigger.click();
    primary.click();
    assert.ok(primary.closest('.editor-file-menu').hidden);
    assert.ok(!pane.hidden && pane.contains(document.activeElement));
    key(document.activeElement, 'Escape');
    assert.ok(pane.hidden);
    assertSameNode(document.activeElement, trigger);
    ribbon.select('Review');
    placement.click();
    assert.ok(!pane.hidden && pane.contains(document.activeElement));
    placement.click();
    assert.ok(pane.hidden);
    assertSameNode(document.activeElement, placement);
    assert.deepEqual(calls, Array(2).fill('https://cellbridge.test/api/document/versions?offset=0'));
});
