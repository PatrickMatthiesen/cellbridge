import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, assertSameNodes, closeAfterTest } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [iconsScript, toolbarScript, commandsScript] = await Promise.all(['editor-icons.js', 'editor-toolbar.js', 'editor-commands.js']
    .map(name => readFile(new URL(name, assets), 'utf8')));

async function setup(t, name, { platform = 'Linux', scheme, recent } = {}) {
    const markup = await readFile(new URL(name + '.html', assets), 'utf8');
    const { window } = new JSDOM(markup, { url: 'https://cellbridge.test/editor', runScripts: 'outside-only' });
    const { document } = window;
    Object.defineProperty(window.navigator, 'platform', { value: platform });
    if (scheme) window.localStorage.setItem('cellbridge.shortcuts', scheme);
    if (recent) window.localStorage.setItem('cellbridge.commands.' + name.toLowerCase(), recent);
    window.Element.prototype.getClientRects = function () {
        return this.closest('[hidden], [inert]') ? [] : [new window.DOMRect(0, 0, 32, 32)];
    };
    window.eval(iconsScript);
    window.eval(toolbarScript);
    window.eval(commandsScript);

    const trigger = document.querySelector('.editor-command-trigger');
    const panel = document.getElementById(trigger.getAttribute('aria-controls'));
    const input = panel.querySelector('[role="combobox"]');
    closeAfterTest(t, window, undefined, {
        close() { if (!panel.hidden) trigger.click(); },
    });
    const key = (node, key, options = {}) => {
        const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...options });
        node.dispatchEvent(event);
        return event;
    };
    const results = () => [...panel.querySelectorAll('[role="option"]')];
    const query = value => {
        input.value = value;
        input.dispatchEvent(new window.Event('input', { bubbles: true }));
        return results();
    };
    return { window, document, trigger, panel, input, key, results, query };
}

test('the shortcut scheme swaps link and search keys without taking Print or AltGr', async t => {
    const { window, document, trigger, panel, input, key } = await setup(t, 'Word', { platform: 'MacIntel' });
    const hint = () => [...trigger.querySelectorAll('kbd')].map(node => node.textContent);
    const meta = { metaKey: true };
    const link = window.CellBridgeCommands;
    assert.deepEqual(hint(), ['⌘', 'Shift', 'P']);
    assert.equal(link.isLinkShortcut(key(document.body, 'k', meta)), true);
    assert.ok(panel.hidden);
    for (const [letter, modifiers] of [['p', meta], ['@', { ctrlKey: true, altKey: true, code: 'KeyQ' }],
        ['Q', { altKey: true, isComposing: true }]]) {
        assert.equal(key(document.body, letter, modifiers).defaultPrevented, false);
        assert.ok(panel.hidden);
    }
    for (const [letter, modifiers] of [['œ', { altKey: true, code: 'KeyQ' }], ['/', { altKey: true, shiftKey: true }],
        ['÷', { altKey: true, code: 'Slash' }], ['P', { ...meta, shiftKey: true }]]) {
        assert.ok(key(document.body, letter, modifiers).defaultPrevented);
        assertSameNode(document.activeElement, input);
        key(input, 'Escape');
    }
    trigger.click();
    panel.querySelector('[data-scheme="modern"]').click();
    assert.deepEqual(hint(), ['⌘', 'K']);
    assert.equal(window.localStorage.getItem('cellbridge.shortcuts'), 'modern');
    assert.equal(link.linkShortcut.label, '⌘+Shift+K');
    assert.equal(key(input, 'p', meta).defaultPrevented, false);
    assert.ok(panel.hidden);
    assert.ok(link.isLinkShortcut(key(document.body, 'K', { ...meta, shiftKey: true })));
    assert.ok(panel.hidden);
    assert.ok(key(document.body, 'k', meta).defaultPrevented);
    assertSameNode(document.activeElement, input);
    const sheets = await setup(t, 'Workbook', { scheme: window.localStorage.getItem('cellbridge.shortcuts') });
    assert.ok(sheets.key(sheets.document.body, 'k', { ctrlKey: true }).defaultPrevented);
    assertSameNode(sheets.document.activeElement, sheets.input);
    assert.equal(sheets.panel.querySelector('[data-scheme=modern]').getAttribute('aria-pressed'), 'true');
});

test('the palette groups live destinations and unavailable tools, and remembers actions only', async t => {
    const { window, document, trigger, panel, input, key, query } = await setup(t, 'Slides', { recent: 'broken' });
    const activated = [];
    document.addEventListener('editorcommands', ({ detail }) => {
        for (const [id, label, options] of [
            ['insert', 'Insert example', { aliases: 'build example' }],
            ['blocked', 'Example', { disabled: true, reason: 'Select a shape.' }],
            ['jump', 'Slide example', { navigate: true, description: 'Møllevej' }]
        ]) detail.items.push({ id, label, ...options, run: () => activated.push(id) });
        detail.suggested.push('insert');
    });
    trigger.click();
    const group = name => panel.querySelector('[role=group][aria-label="' + name + '"]');
    assert.match(group('Suggested').textContent, /Insert example/);
    assert.match(group('Navigate').textContent, /Slide example/);
    const rows = query('Example');
    assert.equal(rows.length, 3);
    assertSameNode(rows.at(-1).parentElement, group('Unavailable'));
    assert.match(rows.at(-1).textContent, /Select a shape/);
    rows.at(-1).click();
    assert.deepEqual(activated, []);
    key(input, 'ArrowUp');
    assert.equal(input.getAttribute('aria-activedescendant'), rows[1].id);
    key(input, 'Enter');
    assert.deepEqual(activated, ['jump']);
    assert.equal(window.localStorage.getItem('cellbridge.commands.slides'), 'broken');
    trigger.click();
    query('build')[0].click();
    assert.deepEqual(activated, ['jump', 'insert']);
    assert.deepEqual(JSON.parse(window.localStorage.getItem('cellbridge.commands.slides')), ['insert']);
    trigger.click();
    assert.match(group('Recent').textContent, /Insert example/);
    assert.equal(query('Møllevej').length, 1);
});

test('Word finds Bold and Heading 2, using the original control with the document selection', async t => {
    const { window, document, trigger, panel, input, key, query } = await setup(t, 'Word');
    assert.ok(trigger.previousElementSibling.matches('.editor-heading'));
    const editor = document.createElement('div');
    editor.className = 'ProseMirror';
    editor.tabIndex = 0;
    editor.contentEditable = 'true';
    editor.textContent = 'Selected words';
    document.getElementById('editor').append(editor);
    document.getElementById('workspace').hidden = false;
    editor.focus();
    const range = document.createRange();
    range.setStart(editor.firstChild, 0);
    range.setEnd(editor.firstChild, 'Selected'.length);
    const selection = document.getSelection();
    selection.addRange(range);
    let restored = 0;
    editor.addEventListener('requesteditorfocus', event => {
        event.preventDefault();
        editor.focus();
        // ProseMirror restores the native selection from its editor state.
        selection.removeAllRanges();
        selection.addRange(range);
        restored++;
    });

    const bold = document.querySelector('[data-mark="bold"]');
    bold.disabled = false;
    const activations = [];
    const record = () => activations.push([document.activeElement, selection.toString()]);
    function checkActivation() {
        assert.equal(activations.length, 1);
        const [target, text] = activations.pop();
        assertSameNode(target, editor);
        assert.equal(text, 'Selected');
    }
    bold.addEventListener('click', record);
    assert.ok(key(editor, 'q', { altKey: true }).defaultPrevented);
    assertSameNode(document.activeElement, input);
    const [option] = query('bold');
    assert.equal(option.querySelector('.editor-command-description').textContent, 'BoldFont');
    assert.deepEqual([...option.querySelectorAll('kbd')].map(key => key.textContent), ['Ctrl', 'B']);
    assert.ok(key(input, 'Enter').defaultPrevented);
    checkActivation();
    assert.equal(restored, 1);
    assert.ok(panel.hidden);

    const heading = document.getElementById('style-heading2');
    heading.disabled = false;
    heading.addEventListener('click', record);
    trigger.dispatchEvent(new window.MouseEvent('mousedown', { bubbles: true, cancelable: true }));
    trigger.click();
    const [style] = query('heading 2');
    assert.match(style.textContent, /Heading 2Styles/);
    style.click();
    checkActivation();
    assert.equal(restored, 2);
    assert.equal(selection.toString(), 'Selected');
});

test('Word opens the original Insert table command and applies a native Zoom choice once', async t => {
    const { document, trigger, panel, input, key, query } = await setup(t, 'Word');
    const table = document.getElementById('word-insert-table');
    assert.equal(table.closest('[role=tabpanel]').hidden, true);
    table.disabled = false;
    const inserts = [];
    table.addEventListener('click', () => {
        inserts.push([document.activeElement, panel.hidden]);
    });
    trigger.click();
    assert.match(query('insert table')[0].textContent, /Insert table/);
    key(input, 'Enter', { repeat: true });
    assert.equal(inserts.length, 0);
    key(input, 'Enter');
    assert.equal(inserts.length, 1);
    assertSameNode(inserts[0][0], table);
    assert.equal(inserts[0][1], true);
    assert.equal(document.querySelector('[aria-selected=true][role=tab]').textContent, 'Insert');

    const zoom = document.getElementById('zoom');
    zoom.disabled = false;
    const changes = [];
    zoom.addEventListener('change', () => changes.push(zoom.value));
    trigger.click();
    assert.match(query('zoom 125%')[0].textContent, /Document zoom: 125%/);
    key(input, 'Enter');
    assert.deepEqual(changes, ['1.25']);
    assert.equal(zoom.value, '1.25');
    assert.ok(panel.hidden);
});

test('Workbook opens a collapsed panel before invoking Insert row and respects contextual availability', async t => {
    const { document, trigger, panel, input, key, query } = await setup(t, 'Workbook');
    const structure = document.getElementById('structure');
    const tools = document.getElementById('row-column-tools');
    const insert = tools.querySelector('[data-structure-command="insertRow"]');
    const hidden = tools.querySelector('[data-structure-command="rowHeight"]');
    const tableTools = document.getElementById('table-tools-button');
    document.querySelector('[data-structure-command="resizeTable"]').disabled = false;
    insert.disabled = hidden.disabled = false;
    hidden.hidden = true;
    const inserts = [];
    let reveals = 0;
    structure.addEventListener('click', () => reveals++);
    insert.addEventListener('click', () => {
        inserts.push([structure.getAttribute('aria-expanded'), tools.hidden]);
    });

    trigger.click();
    assert.equal(query('insert row')[0].getAttribute('aria-disabled'), 'true');
    structure.disabled = false;
    await Promise.resolve();
    assert.equal(query('row height').length, 0);
    assert.equal(query('resize table')[0].getAttribute('aria-disabled'), 'true');
    assert.equal(tableTools.disabled, true);
    const [row] = query('insert row');
    assert.match(row.textContent, /Insert rowRows and columns · Rows/);
    insert.disabled = true;
    key(input, 'Enter');
    assert.equal(reveals, 0);
    assert.deepEqual(inserts, []);
    assert.equal(panel.hidden, false);
    insert.disabled = false;
    await Promise.resolve();
    query('insert row');
    key(input, 'Enter');
    assert.equal(reveals, 1);
    assert.deepEqual(inserts, [['true', false]]);
    assert.equal(panel.hidden, true);
});

test('discovers pinned history and masthead actions once and renders labels as text', async t => {
    const { document, trigger, query } = await setup(t, 'Word');
    const undo = document.getElementById('undo');
    undo.disabled = false;
    assert.ok(undo.closest('.editor-heading'));
    const save = document.getElementById('save');
    const label = 'Save <img src=x onerror=alert(1)>';
    save.disabled = false;
    save.setAttribute('aria-label', label);

    trigger.click();
    const [result, ...others] = query('undo');
    assert.match(result.textContent, /UndoHistory/);
    assert.ok(others.every(item => !item.textContent.startsWith('UndoHistory')));
    const [saveResult] = query(label);
    assert.match(saveResult.textContent, /<img src=x onerror=alert\(1\)>/);
    assertNoNode(saveResult.querySelector('img'));
});

test('Workbook Escape returns to the formula draft and leaves its keyboard handling alone', async t => {
    const { window, document, trigger, panel, input, key, query } = await setup(t, 'Workbook');
    const draft = document.getElementById('value');
    draft.disabled = false;
    draft.value = '=SUM(A1:';
    draft.focus();
    draft.setSelectionRange(5, 7, 'backward');
    let committed = false;
    draft.addEventListener('blur', event => {
        if (!event.relatedTarget?.closest('.editor-toolbar')) committed = true;
    });
    let draftKeys = 0;
    draft.addEventListener('keydown', () => draftKeys++);
    const italic = document.getElementById('italic');
    italic.disabled = false;
    assert.equal(key(draft, 'ArrowDown').defaultPrevented, false);
    assert.equal(key(draft, 'q', { altKey: true, ctrlKey: true }).defaultPrevented, false);
    assert.equal(panel.hidden, true);
    assert.equal(draftKeys, 2);

    draft.dispatchEvent(new window.CompositionEvent('compositionstart', { bubbles: true }));
    assert.equal(key(draft, 'q', { altKey: true, isComposing: true }).defaultPrevented, false);
    trigger.click();
    assert.equal(panel.hidden, true);
    draft.dispatchEvent(new window.CompositionEvent('compositionend', { bubbles: true }));

    assert.ok(key(draft, 'q', { altKey: true }).defaultPrevented);
    const countBefore = draftKeys;
    let escaped = false;
    window.addEventListener('keydown', event => { if (event.key === 'Escape') escaped = true; }, true);
    query('italic');
    assert.ok(key(input, 'Escape').defaultPrevented);
    assert.equal(escaped, false);
    assertSameNode(document.activeElement, draft);
    assert.equal(draft.value, '=SUM(A1:');
    assert.deepEqual([draft.selectionStart, draft.selectionEnd, draft.selectionDirection], [5, 7, 'backward']);
    assert.equal(committed, false);
    assert.equal(draftKeys, countBefore);
    assert.ok(panel.hidden);
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assert.equal(input.hasAttribute('aria-activedescendant'), false);
});

test('Slides isolates arrow keys, hands focus to a menu, and stays closed during presentation and dialogs', async t => {
    const { window, document, trigger, panel, input, key, query } = await setup(t, 'Slides');
    const arrange = document.getElementById('object-actions');
    const align = document.getElementById('align-objects');
    arrange.disabled = align.disabled = false;
    arrange.title = 'Object commands';
    align.title = 'Object commands';
    const canvas = document.getElementById('canvas');
    canvas.hidden = false;
    canvas.focus();
    const clicks = [];
    arrange.addEventListener('click', () => clicks.push(document.activeElement.id));
    align.addEventListener('click', () => clicks.push(document.activeElement.id));
    const leakedKeys = [];
    document.addEventListener('keydown', event => leakedKeys.push(event.key));

    trigger.click();
    const [first, second] = query('object commands');
    assert.equal(input.getAttribute('aria-activedescendant'), first.id);
    assert.ok(key(input, 'ArrowDown').defaultPrevented);
    assert.equal(input.getAttribute('aria-activedescendant'), second.id);
    key(input, 'Enter');
    assert.deepEqual(clicks, ['align-objects']);
    assert.deepEqual(leakedKeys, []);

    canvas.focus();
    trigger.click();
    canvas.dispatchEvent(new window.Event('pointerdown', { bubbles: true }));
    assert.equal(panel.hidden, true);
    assertSameNode(document.activeElement, canvas);
    const dialog = document.getElementById('shape-dialog');
    dialog.open = true;
    assert.equal(key(canvas, 'q', { altKey: true }).defaultPrevented, false);
    trigger.click();
    assert.equal(panel.hidden, true);
    dialog.open = false;
    document.body.classList.add('presenting');
    assert.equal(key(canvas, 'q', { altKey: true }).defaultPrevented, false);
    trigger.click();
    assert.equal(panel.hidden, true);
});

test('search shares the View settings, keeps the desktop preference and lists the active shortcut scheme', async t => {
    const { document, trigger, panel, query, window } = await setup(t, 'Word', { scheme: 'modern' });
    const search = value => {
        if (panel.hidden) trigger.click();
        return query(value);
    };
    assert.ok(trigger.closest('.masthead'));
    assert.equal(trigger.querySelector('.editor-command-label').textContent, 'Search tools and actions...');
    assert.equal(search('switch background').length, 0);
    search('dark theme')[0].click();
    assert.equal(document.body.dataset.editorTheme, 'dark');
    assert.equal(document.getElementById('editor-theme-dark').getAttribute('aria-pressed'), 'true');
    assert.equal(search('dark theme')[0].getAttribute('aria-description'), 'Active');
    search('switch background')[0].click();
    assert.equal(document.body.dataset.pageBackground, 'paper');
    const layouts = search('single-line ribbon');
    assert.equal(layouts.length, 1);
    layouts[0].click();
    assert.equal(document.body.dataset.ribbonLayout, 'single-line');
    assert.equal(search('single-line ribbon')[0].getAttribute('aria-description'), 'Active');
    window.innerWidth = 390;
    window.dispatchEvent(new window.Event('resize'));
    await Promise.resolve();
    assert.equal(search('classic ribbon').length, 0);
    search('keyboard shortcuts')[0].click();
    const shortcuts = document.querySelector('.editor-help-dialog');
    assert.match(shortcuts.textContent, /Ctrl\+K.*Ctrl\+Shift\+P.*Alt\+Q/);
    assert.equal(panel.hidden, true);
});

test('Workbook finds File and hidden formula commands once and anchors to the Formulas placement', async t => {
    const { document, trigger, query, window } = await setup(t, 'Workbook');
    const formula = document.getElementById('formula-functions');
    const print = document.getElementById('print');
    formula.disabled = print.disabled = false;
    document.getElementById('formula-bar').hidden = true;
    const calls = [];
    formula.addEventListener('click', () => calls.push(window.CellBridgeRibbon.anchor(formula)));
    print.addEventListener('click', () => calls.push(print));
    await Promise.resolve();
    trigger.click();
    const functions = query('function help and insertion');
    assert.equal(functions.length, 1);
    functions[0].click();
    assert.equal(document.querySelector('[role=tab][aria-selected=true]').textContent, 'Formulas');
    const placement = document.querySelector('[data-command-ref=formula-functions]');
    assertSameNode(document.activeElement, placement);
    assertSameNodes(calls, [placement]);
    trigger.click();
    const printing = query('print worksheet');
    assert.equal(printing.length, 1);
    printing[0].click();
    assert.ok(print.closest('.editor-file-menu').hidden);
    assertSameNodes(calls, [placement, print]);
});
