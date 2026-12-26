import assert from 'node:assert/strict';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const menuScript = await readAsset('editor-menu.js');
const { outputFiles: [fonts] } = await build({
    entryPoints: [fileURLToPath(new URL('../../src/CellBridge.Editors.AspNetCore/Assets/editor-fonts.js', import.meta.url))],
    bundle: true, format: 'iife', globalName: 'fonts', write: false,
});
const resets = { Word: 'Use style font', Workbook: 'Default', Slides: 'Theme font' };

async function picker(t, editor, { menu = true } = {}) {
    const { window } = new JSDOM(await readAsset(editor + '.html'), { runScripts: 'outside-only' });
    closeAfterTest(t, window);
    const { document } = window;
    if (menu) window.eval(menuScript);
    window.eval(fonts.text);
    const field = document.querySelector('#font-family, #font-name');
    const trigger = document.getElementById(field.id + '-button');
    field.disabled = trigger.disabled = false;
    const changes = [];
    field.addEventListener('change', () => changes.push(field.value));
    const prepare = editor === 'Workbook' ? () => value => changes.push(value) : undefined;
    window.fonts.bindFontPicker(field, resets[editor], prepare);
    return {
        field, trigger, changes, document,
        popup: () => document.getElementById(field.id + '-menu'),
        key(key) {
            const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true });
            document.activeElement.dispatchEvent(event);
            return event;
        },
    };
}

test('the three font menus offer the same presets with editor-specific reset actions', async t => {
    let presets;
    for (const [editor, reset] of Object.entries(resets)) {
        const { field, trigger, popup, key, changes, document } = await picker(t, editor);
        assert.equal(trigger.getAttribute('aria-label'), 'Choose font family');
        trigger.focus();
        assert.equal(key('ArrowDown').defaultPrevented, true);
        assert.equal(trigger.getAttribute('aria-expanded'), 'true');
        const [first, ...choices] = [...popup().querySelectorAll('[role="menuitem"]')];
        assert.equal(first.getAttribute('aria-label'), reset);
        assert.equal(first.getAttribute('aria-current'), 'true');
        const names = choices.map(item => item.getAttribute('aria-label'));
        presets ??= names;
        assert.deepEqual(names, presets);
        if (field.options) assert.deepEqual(Array.from(field.options, option => option.value).slice(2), names);
        key('c');
        key('a');
        key('m');
        assert.equal(document.activeElement.getAttribute('aria-label'), 'Cambria');
        key('Enter');
        assert.deepEqual(changes, ['Cambria']);
        assert.equal(popup(), null);
        assert.equal(trigger.getAttribute('aria-expanded'), 'false');
        if (field.options) assertSameNode(document.activeElement, field);
    }
    assert.equal(new Set(presets).size, presets.length);
    for (const name of ['Aptos Display', 'Courier New', 'Segoe UI', 'Times New Roman']) assert.ok(presets.includes(name));
});

test('native selects retain keyboard handling and preset options without the shared toolbar', async t => {
    for (const editor of ['Word', 'Slides']) {
        const { field, key, changes } = await picker(t, editor, { menu: false });
        field.focus();
        for (const name of ['ArrowDown', 'a', ' ']) assert.equal(key(name).defaultPrevented, false);
        assert.equal(field.options[0].value, '');
        assert.equal(field.options[1].disabled, true);
        field.value = 'Courier New';
        assert.equal(field.value, 'Courier New');
        assert.deepEqual(changes, []);
    }
});

test('mixed values have no checked menu item and reset to the empty value', async t => {
    for (const editor of Object.keys(resets)) {
        const { field, trigger, popup, changes } = await picker(t, editor);
        if (field.options) field.selectedIndex = 1;
        else field.placeholder = 'Mixed';
        trigger.click();
        assertNoNode(popup().querySelector('[aria-current]'));
        assertNoNode(popup().querySelector('[aria-label="Mixed"]'));
        popup().querySelector('button').click();
        assert.deepEqual(changes, ['']);
    }
});

test('imported and typed names survive cancellation and unavailable targets reject late choices', async t => {
    for (const editor of Object.keys(resets)) {
        const { field, trigger, popup, key, document, changes } = await picker(t, editor);
        const custom = 'Foundry Sans';
        if (field.options) field.append(new document.defaultView.Option(custom, custom));
        field.value = custom;
        if (field.options) field.click();
        else trigger.click();
        assert.equal(popup().querySelector('[aria-current]').getAttribute('aria-label'), custom);
        key('ArrowDown');
        key('Escape');
        assertSameNode(document.activeElement, trigger);
        assert.equal(field.value, custom);
        trigger.click();
        field.disabled = true;
        popup().querySelector('[aria-label="Arial"]').click();
        assert.deepEqual(changes, []);
    }
});
