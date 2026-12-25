import assert from 'node:assert/strict';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';
import { readAsset as read } from './test-assets.mjs';

const scripts = await Promise.all(['editor-session.js', 'editor-toolbar.js', 'editor-colors.js'].map(read));

async function setup(t, name) {
    const { window } = new JSDOM(await read(name + '.html'), { runScripts: 'outside-only' });
    t.after(() => window.close());
    const { document } = window;
    const find = selector => document.querySelector(selector);
    const anchor = new window.DOMRect(80, 60, 34, 34);
    window.Element.prototype.getClientRects = function () {
        return this.closest('[hidden], dialog:not([open])') ? [] : [this.getBoundingClientRect()];
    };
    window.Element.prototype.getBoundingClientRect = function () {
        return this.id === 'editor-color-palette' ? new window.DOMRect(0, 0, 268, 240) : anchor;
    };
    for (const script of scripts) window.eval(script);
    function fire(node, type, key) {
        const Event = key ? window.KeyboardEvent : window.MouseEvent;
        return node.dispatchEvent(new Event(type, { bubbles: true, cancelable: true, key }));
    }
    const key = value => fire(document.activeElement, 'keydown', value);
    const palette = () => find('#editor-color-palette');
    return { window, document, find, palette, key, fire, anchor };
}

for (const name of ['Word', 'Workbook', 'Slides']) {
    test(name + ' color fields share the palette and emit input then change on the original field', async t => {
        const { document, find, palette, fire } = await setup(t, name);
        let shared;
        const events = [];
        for (const type of ['input', 'change']) {
            document.addEventListener(type, event => events.push([event.target, type, event.target.value]));
        }
        for (const field of document.querySelectorAll('input[type="color"]')) {
            for (const node of document.querySelectorAll('[hidden], fieldset:disabled')) {
                if (node.contains(field)) node.hidden = node.disabled = false;
            }
            if (field.closest('dialog')) field.closest('dialog').open = true;
            field.disabled = false;
            field.focus();
            assert.equal(fire(field, 'click'), false, 'native color chooser is canceled');
            assert.equal(field.getAttribute('aria-expanded'), 'true');
            assert.equal(field.getAttribute('aria-controls'), palette().id);
            shared ??= palette();
            assert.equal(palette(), shared);
            assert.ok(find('[aria-label="Theme colors"]'));
            assert.equal(!!find('.editor-color-reset'), name === 'Workbook' && field.id === 'fill-color');
            const red = find('[aria-label="Standard colors"] [data-color="#ff0000"]');
            assert.match(red.getAttribute('aria-label'), /Red #FF0000/);
            red.click();
            assert.deepEqual(events.splice(0), [[field, 'input', '#ff0000'], [field, 'change', '#ff0000']]);
            assert.equal(palette(), null);
            assert.equal(field.getAttribute('aria-expanded'), 'false');
            assert.equal(document.activeElement, field);
            if (field.closest('dialog')) field.closest('dialog').open = false;
        }
    });
}

test('arrow keys move one tab stop without applying, Escape restores the toolbar, outside focus stays outside', async t => {
    const { document, find, palette, key, fire } = await setup(t, 'Word');
    const field = find('#text-color');
    field.disabled = false;
    field.focus();
    assert.equal(key('ArrowDown'), false);
    assert.equal(document.activeElement.getAttribute('aria-pressed'), 'true');
    const buttons = palette().querySelectorAll('[data-color]');
    for (const [command, index] of [['Home', 0], ['ArrowRight', 1], ['ArrowDown', 9], ['ArrowLeft', 8],
        ['ArrowUp', 0], ['End', buttons.length - 1]]) {
        assert.equal(key(command), false);
        assert.equal(document.activeElement, buttons[index]);
        assert.equal(palette().querySelectorAll('[tabindex="0"]').length, 1);
    }
    assert.equal(key('Escape'), false);
    assert.equal(field.value, '#000000');
    assert.equal(document.activeElement, field);
    assert.equal(palette(), null);
    assert.equal(key(' '), false);
    const outside = find('.editor-skip');
    assert.equal(fire(outside, 'pointerdown'), true);
    assert.equal(palette(), null);
    field.focus();
    assert.equal(key('Enter'), false);
    outside.focus();
    assert.equal(palette(), null);
    assert.equal(document.activeElement, outside);
});

test('No fill shares keyboard navigation with colors without emitting a fallback color', async t => {
    const { document, find, palette, key } = await setup(t, 'Workbook');
    const field = find('#fill-color'), action = find('#no-fill');
    field.disabled = action.disabled = false;
    field.value = '#ffffff';
    const events = [];
    action.addEventListener('click', () => events.push('reset'));
    for (const type of ['input', 'change']) field.addEventListener(type, () => events.push(type));
    field.focus();
    key('ArrowDown');
    const reset = palette().firstElementChild;
    assert.equal(reset.textContent, 'No fill');
    assert.equal(reset.getAttribute('aria-pressed'), 'false');
    assert.equal(document.activeElement.dataset.color, '#ffffff');
    key('ArrowRight');
    key('ArrowUp');
    assert.equal(document.activeElement, reset);
    key('ArrowDown');
    assert.equal(document.activeElement.dataset.color, '#ffffff');
    key('Home');
    assert.equal(document.activeElement, reset);
    assert.equal(palette().querySelectorAll('[tabindex="0"]').length, 1);
    key('Escape');
    assert.equal(document.activeElement, field);
    assert.deepEqual(events, []);
    key('Enter');
    find('.editor-color-reset').click();
    assert.equal(document.activeElement, field);
    assert.equal(palette(), null);
    assert.deepEqual(events, ['reset']);
    field.click();
    assert.equal(find('[aria-label="Recent colors"]'), null);
    field.disabled = true;
    find('.editor-color-reset').click();
    assert.deepEqual(events, ['reset']);
});

test('Search tools opens the shared palette without requesting a native color picker', async t => {
    const { window, find, palette, key } = await setup(t, 'Word');
    window.eval(await read('editor-commands.js'));
    const field = find('#text-color');
    field.disabled = false;
    let native = 0;
    field.showPicker = () => native++;
    find('.editor-command-trigger').click();
    const search = find('.editor-command-input');
    search.value = 'Text color';
    search.dispatchEvent(new window.Event('input', { bubbles: true }));
    key('Enter');
    assert.equal(native, 0);
    assert.ok(palette());
    assert.equal(field.getAttribute('aria-expanded'), 'true');
});

test('floating color popover obeys Rule 3 (swatches only, no hex input or Apply button) while docked render supports custom hex and shared recents', async t => {
    const { window, document, find, palette, key } = await setup(t, 'Workbook');
    const font = find('#font-color'), fill = find('#fill-color');
    font.disabled = fill.disabled = false;
    font.click();
    assert.equal(palette().querySelector('input'), null, 'floating popover has no text inputs');
    assert.equal(palette().querySelector('.editor-color-custom'), null, 'floating popover has no Apply form');
    assert.equal(palette().querySelector('[role="alert"]'), null, 'floating popover has no inline alert');
    assert.equal(key('Escape'), false);
    assert.equal(palette(), null);

    // Docked side-panel color editors opt into custom hex entry and share recent colors.
    const host = document.createElement('div');
    document.body.append(host);
    let chosen = '';
    const { hex, use } = window.CellBridgeColors.render(host, '#000000', color => { chosen = color; }, 'docked-color', undefined, { customHex: true });
    hex.focus();
    hex.value = '#0011zz';
    assert.equal(key('Enter'), false);
    assert.equal(hex.getAttribute('aria-invalid'), 'true');
    assert.equal(chosen, '');
    hex.value = 'AbC';
    assert.equal(key('Enter'), false);
    assert.equal(chosen, '#aabbcc');

    fill.click();
    find('[aria-label="Recent colors"] [data-color="#aabbcc"]').click();
    assert.equal(fill.value, '#aabbcc');
    fill.click();
    assert.equal(palette().querySelectorAll('[aria-label="Recent colors"] button').length, 1);
    assert.equal(document.activeElement.dataset.color, '#aabbcc');
    assert.equal(document.activeElement.getAttribute('aria-pressed'), 'true');
    key('Escape');

    hex.value = '#123456';
    use.click();
    assert.equal(chosen, '#123456');
});

test('a pointer choice restores Word editor focus and can apply the fallback color to a mixed selection', async t => {
    const { document, find, fire } = await setup(t, 'Word');
    const editor = document.createElement('div');
    editor.tabIndex = 0;
    editor.className = 'ProseMirror';
    document.body.append(editor);
    editor.focus();
    const field = find('#text-color');
    field.disabled = false;
    field.parentElement.dataset.mixed = '';
    const events = [];
    editor.addEventListener('requesteditorfocus', event => {
        events.push('restore');
        event.preventDefault();
        editor.focus();
    });
    field.addEventListener('change', () => events.push(field.value));
    assert.equal(fire(field, 'mousedown'), false);
    field.click();
    assert.equal(find('#editor-color-palette [aria-pressed="true"]'), null);
    find('[data-color="#000000"]').click();
    assert.deepEqual(events, ['restore', '#000000']);
    assert.equal(document.activeElement, editor);
});

test('slide insertion swatches and custom hex stay inside CellBridgePanel and Escape dismisses one level', async t => {
    const { window, document, find, palette, fire, key } = await setup(t, 'Slides');
    const dialog = find('#shape-dialog'), field = find('#shape-fill');
    window.CellBridgePanel.open(dialog, find('#canvas'));
    field.focus();
    field.click();
    assert.ok(dialog.contains(palette()));
    assert.equal(dialog.querySelector('dialog, [aria-modal="true"]'), null);
    const swatch = find('[data-color="#107349"]');
    fire(swatch, 'pointerdown');
    swatch.focus();
    swatch.click();
    assert.equal(field.value, '#107349');
    assert.equal(document.activeElement, field);
    assert.equal(dialog.open, true);
    field.click();
    assert.equal(key('Escape'), false);
    assert.equal(palette(), null);
    assert.equal(dialog.open, true);
    assert.equal(key('Escape'), false);
    assert.equal(dialog.open, false);
});

test('Slides table inspector stays open on palette interaction, Escape dismisses picker before parent side panel', async t => {
    const { window, document, find, fire, key, palette } = await setup(t, 'Slides');
    window.eval(await read('editor-sidepanel.js'));
    const tools = find('#table-tools'), field = find('#table-fill');
    window.CellBridgeSidePanel.open({
        id: 'slides-table-tools',
        title: 'Table properties',
        content: tools,
    });
    field.click();
    assert.ok(palette());
    assert.equal(field.getAttribute('aria-expanded'), 'true');
    // Escape inside the nested color picker must dismiss only the picker, not the parent side panel.
    assert.equal(key('Escape'), false);
    assert.equal(palette(), null);
    assert.equal(field.getAttribute('aria-expanded'), 'false');
    assert.equal(tools.hidden, false);
    assert.equal(window.CellBridgeSidePanel.isOpen('slides-table-tools'), true);

    field.click();
    const button = find('[data-color="#ff9900"]');
    fire(button, 'pointerdown');
    button.click();
    assert.equal(field.value, '#ff9900');
    assert.equal(document.activeElement, field);
    assert.equal(tools.hidden, false);
    assert.equal(palette(), null);
    assert.equal(key('Escape'), false);
    assert.equal(tools.hidden, true);
    assert.equal(window.CellBridgeSidePanel.isOpen(), false);
});

test('disabled, read-only and newly unavailable inputs cannot apply a swatch', async t => {
    const { find, fire, palette } = await setup(t, 'Word');
    const field = find('#text-color');
    assert.equal(fire(field, 'click'), false);
    assert.equal(palette(), null);
    field.disabled = false;
    field.readOnly = true;
    field.click();
    assert.equal(palette(), null);
    field.readOnly = false;
    field.click();
    field.disabled = true;
    find('[data-color="#ff0000"]').click();
    assert.equal(field.value, '#000000');
    field.disabled = false;
    field.click();
    field.parentElement.hidden = true;
    await Promise.resolve();
    assert.equal(palette(), null);
});

test('the palette follows its anchor and flips above near the bottom of the visual viewport', async t => {
    const { window, find, palette, anchor } = await setup(t, 'Workbook');
    const viewport = window.visualViewport = Object.assign(new window.EventTarget(), {
        width: 600, height: 480, offsetLeft: 0, offsetTop: 0,
    });
    const field = find('#font-color');
    field.disabled = false;
    field.click();
    assert.equal(palette().style.top, '99px');
    anchor.x = 560;
    anchor.y = 420;
    viewport.dispatchEvent(new window.Event('scroll'));
    assert.equal(palette().style.left, '324px');
    assert.equal(palette().style.top, '175px');
    Object.assign(viewport, { width: 250, height: 215, offsetLeft: 20, offsetTop: 12 });
    viewport.dispatchEvent(new window.Event('resize'));
    assert.equal(palette().style.maxWidth, '234px');
    assert.equal(palette().style.maxHeight, '199px');
});
