import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { readAsset } from './test-assets.mjs';

const [html, ...scripts] = await Promise.all(['Slides.html', 'editor-session.js', 'editor-toolbar.js',
    'editor-commands.js', 'editor-menu.js', 'editor-colors.js', 'slides.js']
    .map(readAsset));

const empty = {
    id: 8, x: 10, y: 10, width: 75, height: 45, fontSize: 12, paragraphs: [], canAddText: true,
    drawing: { geometry: 'rect', fill: '#FFFFEE', rotation: 0 },
};
function filled(text, format = {}, box = {}) {
    const { canAddText, ...shape } = empty;
    return { ...shape, paragraphs: [{ text, format, readOnly: false }], canEditTextBox: true,
        textBox: { left: 9, top: 5, right: 7, bottom: 3, anchor: 'ctr',
            leftInset: 6, topInset: 4, rightInset: 5, bottomInset: 2, ...box } };
}

async function editor(t, ...replies) {
    const { window } = new JSDOM(html, { url: 'https://cellbridge.test/slides', runScripts: 'outside-only' });
    t.after(() => window.close());
    const { document } = window;
    window.TextEncoder = TextEncoder;
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.Element.prototype.getClientRects = function () {
        return this.closest('[hidden], [inert]') ? [] : [new window.DOMRect(0, 0, 32, 32)];
    };
    const requests = [];
    window.fetch = async (_, options) => {
        if (options.body) requests.push(JSON.parse(options.body));
        const n = requests.length;
        const shape = await replies[n];
        if (shape instanceof Response) return shape;
        return Response.json({ name: 'Deck', canEdit: true, version: 'v' + n, csrfToken: 'csrf', history: 'h' + n,
            deck: { width: 100, height: 80, slides: [{ slideId: 256, shapes: [shape] }] } });
    };
    const get = selector => document.querySelector(selector);
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(get('#save-status').textContent, 'Saved', get('#message').textContent);
    return {
        document, requests, get,
        object: () => get('#canvas .shape'), field: () => get('#canvas textarea'),
        key(target, key, options) {
            return target.dispatchEvent(new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...options }));
        },
        input(text) {
            const field = get('#canvas textarea');
            field.value = text;
            field.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType: 'insertText', data: text }));
        },
        change(selector, value) {
            const control = get(selector);
            control.focus();
            control.value = value;
            control.dispatchEvent(new window.Event('change', { bubbles: true }));
        },
        tools() {
            get('#text-tools-button').click();
            assert.equal(get('#text-tools').hidden, false);
        },
    };
}

test('typing on an empty shape creates native multiline text once and keeps edits during save', async t => {
    const pending = Promise.withResolvers();
    const { object, field, get, document, key, input, requests } = await editor(t, empty, pending.promise,
        filled('Q3\nRevenue!'));
    object().click();
    assert.equal(get('#add-shape-text').hidden, false);
    assert.equal(key(object(), 'Q', { shiftKey: true }), false);
    assert.equal(field().value, 'Q');
    assert.equal(document.activeElement, field());
    assert.ok(object().classList.contains('movable'));
    input('Q3\nRevenue');
    assert.equal(get('#thumbnails .shape-text p').textContent, 'Q3\nRevenue');
    get('#save').click();
    await setImmediate();
    assert.deepEqual(requests[0].edit, { kind: 'shapeText', shape: 8, slide: 0, text: 'Q3\nRevenue' });
    assert.equal(get('#undo').disabled, true);
    const original = field();
    input('Q3\nRevenue!');
    field().setSelectionRange(3, 5);
    pending.resolve(filled('Q3\nRevenue'));
    await setImmediate();
    assert.equal(field(), original);
    assert.equal(document.activeElement, field());
    assert.deepEqual([field().selectionStart, field().selectionEnd], [3, 5]);
    assert.equal(get('#add-shape-text').hidden, true);
    assert.equal(get('#canvas .shape-text').style.justifyContent, 'safe center');
    assert.deepEqual(requests[1].changes, [{ slide: 0, shape: 8, paragraph: 0, text: 'Q3\nRevenue!' }]);
    get('#undo').click();
    assert.equal(field().value, 'Q3\nRevenue');
    assert.equal(requests.length, 2);
});

test('double-click starts inline editing and creation can be undone and redone', async t => {
    const { object, field, get, document, input, requests } = await editor(t, empty, filled('Sales'), empty, filled('Sales'));
    object().dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    assert.equal(document.activeElement, field());
    assert.equal(get('#save').disabled, true);
    input('Sales');
    get('#save').click();
    await setImmediate();
    assert.equal(get('#save-status').textContent, 'Saved');
    get('#undo').click();
    await setImmediate();
    assert.equal(requests[1].restore, 'h1');
    assert.equal(field(), null);
    assert.equal(get('#add-shape-text').disabled, false);
    get('#redo').click();
    await setImmediate();
    assert.equal(requests[2].restore, 'h2');
    assert.equal(field().value, 'Sales');
});

test('no text creation or box controls without explicit permission', async t => {
    const { object, get, field, key, requests } = await editor(t, { ...empty, canAddText: undefined });
    object().click();
    key(object(), 'a');
    key(object(), 'Enter');
    assert.equal(field(), null);
    assert.equal(get('#add-shape-text').hidden, true);
    assert.equal(get('#text-tools-button').disabled, true);
    assert.deepEqual(requests, []);
});

test('the command palette starts inline shape text and offers paragraph layout commands', async t => {
    const { document, field, object, get, key } = await editor(t, empty);
    object().click();
    function command(query) {
        get('.editor-command-trigger').click();
        const search = get('.editor-command-input');
        search.value = query;
        search.dispatchEvent(new document.defaultView.Event('input', { bubbles: true }));
        key(search, 'Enter');
    }
    command('Add text');
    assert.equal(document.activeElement, field());
    command('Character spacing');
    assert.equal(document.activeElement, get('#character-spacing'));
    key(document.activeElement, 'Escape');
    assert.equal(get('#text-tools').hidden, true);
});

test('text layout edits direct insets, anchor and wrap separately and preserves the caret', async t => {
    const { get, document, requests, field, tools, change } = await editor(t, filled('Quarter'),
        filled('Quarter', {}, { left: 13.5, leftInset: 10.5 }),
        filled('Quarter', {}, { left: 13.5, leftInset: 10.5, anchor: 'dist' }),
        filled('Quarter', {}, { left: 13.5, leftInset: 10.5, anchor: 'dist', wrap: false }));
    field().focus();
    field().setSelectionRange(1, 4, 'backward');
    tools();
    assert.deepEqual(['left', 'top', 'right', 'bottom'].map(key => get('#text-inset-' + key).value), ['6', '4', '5', '2']);
    change('#text-inset-left', '10.5');
    await setImmediate();
    assert.equal(get('#text-tools').hidden, false);
    assert.deepEqual([field().selectionStart, field().selectionEnd, field().selectionDirection], [1, 4, 'backward']);
    assert.equal(get('#canvas .shape-text').style.inset, '5cqw 7cqw 3cqw 13.5cqw');
    change('#text-anchor', 'dist');
    await setImmediate();
    assert.equal(get('#text-wrap').getAttribute('aria-pressed'), 'true');
    get('#text-wrap').click();
    await setImmediate();
    field().focus();
    assert.equal(document.activeElement, field());
    assert.deepEqual([field().selectionStart, field().selectionEnd, field().selectionDirection], [1, 4, 'backward']);
    assert.equal(field().wrap, 'off');
    assert.deepEqual(requests.map(request => request.edit), [{ left: 10.5 }, { anchor: 'dist' }, { wrap: false }]
        .map(textBox => ({ slide: 0, shape: 8, kind: 'textBox', textBox })));
    for (const selector of ['#canvas', '#thumbnails']) {
        const text = get(selector + ' .shape-text');
        assert.equal(text.style.justifyContent, 'space-around');
        assert.ok(text.hasAttribute('data-no-wrap'));
    }
});

test('paragraph spacing and justification render in both views and use text history', async t => {
    const { get, field, tools, key, requests } = await editor(t, filled('Overview'),
        filled('Overview', { characterSpacing: -0.75, align: 'thaiDist' }));
    field().focus();
    tools();
    const spacing = get('#character-spacing');
    spacing.focus();
    spacing.value = '-0.75';
    key(spacing, 'Enter');
    assert.equal(field().parentElement.style.letterSpacing, '-0.75cqw');
    get('#undo').click();
    assert.equal(field().parentElement.style.letterSpacing, 'normal');
    get('#redo').click();
    for (const align of ['just', 'justLow', 'dist', 'thaiDist']) {
        const button = get('[data-align="' + align + '"]');
        button.click();
        assert.equal(button.getAttribute('aria-pressed'), 'true');
        for (const line of [field().parentElement, get('#thumbnails .shape-text p')]) {
            assert.equal(line.style.letterSpacing, '-0.75cqw');
            assert.equal(line.style.textAlign, 'justify');
            assert.equal(line.style.textAlignLast, align.startsWith('just') ? '' : 'justify');
        }
    }
    get('#save').click();
    await setImmediate();
    assert.deepEqual(requests[0].changes, [{ slide: 0, shape: 8, paragraph: 0, text: 'Overview',
        format: { characterSpacing: -0.75, align: 'thaiDist' } }]);
    assert.equal(get('#save-status').textContent, 'Saved');
});

test('mixed spacing can be cancelled or set to the first run value without changing the box', async t => {
    const original = filled('Sales', { characterSpacing: 1.55 });
    Object.assign(original.paragraphs[0], { mixed: true, mixedProperties: ['characterSpacing'] });
    delete original.canEditTextBox;
    const { get, field, tools, key, change, requests, document } = await editor(t, original, filled('Sales', { characterSpacing: 1.55 }));
    field().focus();
    tools();
    assert.equal(get('#text-box-layout').hidden, true);
    const input = get('#character-spacing');
    assert.equal(input.placeholder, 'Mixed');
    input.focus();
    input.value = '2';
    input.dispatchEvent(new document.defaultView.Event('input', { bubbles: true }));
    assert.equal(get('#save-status').textContent, 'Draft');
    key(input, 'Escape');
    assert.equal(get('#save-status').textContent, 'Saved');
    assert.equal(input.value, '');
    assert.equal(get('#text-tools').hidden, false);
    key(input, 'Escape');
    assert.equal(get('#text-tools').hidden, true);
    tools();
    change('#character-spacing', '1.55');
    get('#save').click();
    await setImmediate();
    assert.deepEqual(requests[0].changes[0].format, { characterSpacing: 1.55 });
    assert.equal(get('#undo').disabled, true);
});

test('a grouped shape with fixed geometry permits text edits and queues formatting after creation', async t => {
    const group = { groupPath: [11], groupMatrix: { a: 1, b: 0, c: 0, d: 1 } };
    const { get, object, field, input, requests, key } = await editor(t, { ...empty, ...group },
        { ...filled('Growth'), ...group }, { ...filled('Growth', { bold: true }), ...group });
    object().focus();
    key(object(), 'Enter');
    input('Growth');
    get('#bold').click();
    assert.equal(get('.object-handle'), null);
    get('#save').click();
    await setImmediate();
    assert.deepEqual(requests[0].edit, { kind: 'shapeText', slide: 0, shape: 8, text: 'Growth' });
    assert.deepEqual(requests[1].changes[0].format, { bold: true });
    assert.equal(get('#save-status').textContent, 'Saved');
    get('#undo').click();
    assert.equal(field().parentElement.style.fontWeight, '400');
});

test('a stale shape creation keeps the draft for recovery and never resends as a paragraph', async t => {
    const conflict = Response.json({ error: 'The presentation changed.' }, { status: 409 });
    const { object, input, field, get, requests } = await editor(t, empty, conflict);
    object().click();
    get('#add-shape-text').click();
    input('Forecast');
    get('#save').click();
    await setImmediate();
    assert.equal(field().value, 'Forecast');
    assert.equal(get('#save-status').textContent, 'Reload required');
    assert.equal(requests.length, 1);
    assert.equal(requests[0].edit.kind, 'shapeText');
});

test('table character spacing uses the selected cell address and retains run overrides', async t => {
    const table = characterSpacing => ({
        ...empty, drawing: undefined, canAddText: undefined,
        table: { canEdit: true, columns: [75], rows: [{ height: 45, cells: [{
            column: 0, colSpan: 1, rowSpan: 1, text: 'AB', format: { characterSpacing },
            textRuns: [{ start: 1, length: 1, format: { characterSpacing: 0 } }],
        }] }] },
    });
    const { get, tools, requests, change } = await editor(t, table(2), table(3));
    get('#canvas td').click();
    tools();
    assert.equal(get('#character-spacing').value, '2');
    assert.equal(get('#canvas td span').style.letterSpacing, 'normal');
    change('#character-spacing', '3');
    await setImmediate();
    assert.deepEqual(requests[0].edit, { kind: 'tableTextFormat', slide: 0, shape: 8, row: 0, column: 0,
        tableFormat: { characterSpacing: 3 } });
});
