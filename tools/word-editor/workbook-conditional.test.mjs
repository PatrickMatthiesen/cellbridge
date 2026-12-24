import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'editor-colors.js', 'editor-commands.js', 'editor-menu.js',
    'workbook-client.js', 'workbook-summary.js', 'workbook-charts.js', 'editor-session.js', 'workbook.js',
].map(name => readFile(new URL(name, assets), 'utf8')));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const sheet = 'Overview';
const range = (startRow, startColumn, endRow = startRow, endColumn = startColumn) =>
    ({ startRow, startColumn, endRow, endColumn });
const warning = { editable: true, color: '#8B4800', fill: '#FFF0D7', bold: true };
const numeric = { ...warning, priority: 1, range: range(14, 12), comparison: { operator: 'lessThan', first: 0 } };
const text = { ...warning, priority: 7, range: range(23, 8), text: 'Resolve gaps' };

async function openWorkbook(t, initial, ...saves) {
    const url = '/api/workbooks/' + id;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
    const { document, Event, KeyboardEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} disconnect() {} };
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.Element.prototype.getClientRects = function () {
        return this.closest('[hidden], [inert]') ? [] : [new window.DOMRect(0, 0, 32, 32)];
    };
    window.HTMLDialogElement.prototype.showModal = function () { this.open = true; };
    window.HTMLDialogElement.prototype.close = function () {
        this.open = false;
        this.dispatchEvent(new Event('close'));
    };
    element('structure-dialog').showModal = () => assert.fail('Rule editing must stay non-modal');
    const posts = [];
    window.fetch = async (_, { body }) => {
        if (body) posts.push(JSON.parse(body));
        const rules = body ? saves.shift() : initial;
        if (rules instanceof Response) return rules;
        assert.ok(rules, 'Unexpected save');
        return Response.json({
            name: 'Planning', canWrite: true, canEdit: true, version: 'v' + (posts.length + 1), csrfToken: 'token',
            ...(posts.length && { history: 'h' + posts.length }),
            sheets: [{ name: sheet, readOnly: false, readOnlyRanges: [], layout: { conditionalFormats: rules },
                cells: (posts.at(-1)?.changes ?? []).map(({ address, value }) =>
                    ({ address, value, formula: null, rawType: 'string', readOnly: false })) }],
        });
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('address').value, 'A1', element('notice-text').textContent);
    function input(field, value) {
        field.value = value;
        field.dispatchEvent(new Event('input', { bubbles: true }));
        field.dispatchEvent(new Event('change', { bubbles: true }));
    }
    function key(target, key, modifiers = {}) {
        target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers }));
    }
    const panel = element('structure-dialog');
    const button = element('conditional-rules');
    const apply = element('structure-apply');
    const list = element('rule-list');
    return {
        document, element, grid, button, panel, list, apply, posts, input, key,
        open() { button.click(); assert.ok(panel.open); },
        select(address) {
            const box = element('address');
            box.focus();
            box.value = address;
            key(box, 'Enter');
        },
        field(name, value) { input(element('rule-' + name), value); },
        async save() {
            assert.equal(apply.disabled, false, element('rule-error').textContent);
            apply.click();
            await setImmediate();
        },
    };
}

test('the palette opens rules at the toolbar, selects the active cell and preserves original text case', async t => {
    const overview = [text, { ...numeric, priority: 2, range: range(14, 4) }, numeric,
        ...[19, 20, 21, 22].map(row => ({ ...warning, priority: row - 16, range: range(row, 8),
            comparison: { operator: 'greaterThan', first: 0 } }))];
    const { document, element, button, grid, key, input, field, select, panel, list, posts, save } =
        await openWorkbook(t, overview, [numeric]);
    select('H23');
    button.getBoundingClientRect = () => ({ top: 50, left: 80, right: 130, bottom: 82 });
    key(grid, 'q', { altKey: true });
    const search = document.querySelector('.editor-command-input');
    input(search, 'Manage conditional formatting rules');
    key(search, 'Enter');
    assert.ok(panel.open && panel.hasAttribute('data-editor-panel'));
    assert.equal(panel.style.top, '87px');
    assert.equal(document.activeElement, list);
    assert.deepEqual([...list.options].map(option => option.value), ['1', '2', '3', '4', '5', '6', '7']);
    assert.equal(list.value, '7');
    assert.equal(element('rule-text').value, 'Resolve gaps');
    assert.equal(element('rule-fill').value, '#fff0d7');
    assert.ok(element('rule-comparison').hidden);
    field('text', '  ');
    assert.match(element('rule-error').textContent, /Enter text/);
    field('text', 'Check "stock"');
    assert.ok(list.disabled && element('remove-rule').disabled);
    element('rule-bold').click();
    element('rule-italic').click();
    element('rule-use-color').click();
    key(element('rule-fill'), 'Enter');
    document.querySelector('#editor-color-palette [data-color="#107349"]').click();
    element('rule-stop').click();
    field('priority', '2');
    field('range', ' $h$22:$h$23 ');
    await save();
    assert.deepEqual(posts, [{ version: 'v1', edit: { kind: 'editRule', sheet, range: 'H22:H23',
        rule: { id: 7, priority: 2, text: 'Check "stock"', color: '', fill: '#107349', bold: false, italic: true, stopIfTrue: true } } }]);
    assert.equal(panel.open, false);
});

test('rule changes reset cleanly, patch only the chosen comparison and restore through shared undo and redo', async t => {
    const orders = { ...numeric, priority: 2, range: range(7, 21, 30), stopIfTrue: true };
    const comparison = { operator: 'notBetween', first: -1.5, second: 5 };
    const saved = { ...orders, comparison, stopIfTrue: false };
    const { element, field, open, apply, list, posts, save } =
        await openWorkbook(t, [numeric, orders], [saved], [], [saved], []);
    open();
    field('list', '2');
    assert.equal(element('rule-range').value, 'U7:U30');
    assert.equal(element('rule-first').value, '0');
    assert.ok(apply.disabled);
    field('first', '4');
    element('reset-rule').click();
    assert.equal(element('rule-first').value, '0');
    assert.equal(list.disabled, false);
    field('operator', 'notBetween');
    assert.ok(apply.disabled);
    field('first', '-1.5');
    field('second', '5');
    element('rule-stop').click();
    await save();
    assert.deepEqual(posts[0].edit, { kind: 'editRule', sheet, range: 'U7:U30', rule: { id: 2, comparison, stopIfTrue: false } });
    open();
    assert.equal(element('rule-second').value, '5');
    element('remove-rule').click();
    await setImmediate();
    assert.deepEqual(posts[1].edit, { kind: 'removeRule', sheet, range: '', rule: { id: 2 } });
    assert.equal(element('conditional-rules').disabled, true);
    element('undo').click();
    await setImmediate();
    assert.deepEqual(posts[2], { version: 'v3', history: 'h2', restore: 'h2' });
    assert.equal(element('conditional-rules').disabled, false);
    element('redo').click();
    await setImmediate();
    assert.deepEqual(posts[3], { version: 'v4', history: 'h3', restore: 'h3' });
});

test('rejects invalid addresses, blocks stale selections, preserves refused drafts and cancels with Escape', async t => {
    const { element, open, field, key, select, panel, posts, save, apply } = await openWorkbook(t, [numeric],
        Response.json({ error: 'This priority would change another rule.' }, { status: 422 }));
    open();
    field('priority', '1.5');
    assert.ok(apply.disabled);
    field('priority', '5');
    for (const value of [' ', 'B2:A1', 'A1,C2', 'A1:A2:A3', 'A10001', 'Sheet!A1']) {
        field('range', value);
        assert.ok(apply.disabled, value);
        assert.equal(element('rule-range').getAttribute('aria-invalid'), 'true');
    }
    field('range', 'B2');
    select('C2');
    assert.ok(apply.disabled && element('remove-rule').disabled);
    select('A1');
    await save();
    assert.ok(panel.open);
    assert.match(element('structure-message').textContent, /priority/);
    assert.equal(element('rule-range').value, 'B2');
    key(element('rule-range'), 'Escape');
    assert.equal(panel.open, false);
    assert.equal(posts.length, 1);
});

test('only unique, explicitly editable rules are available', async t => {
    const { button } = await openWorkbook(t, [numeric, { ...numeric, editable: undefined }, { ...text, editable: false }]);
    assert.equal(button.disabled, true);
});

test('color scales retain stop shapes and data bars validate integer percentages', async t => {
    const minimum = { kind: 'min', color: '#FF0000' };
    const maximum = { kind: 'max', color: '#008000' };
    const scale = { editable: true, priority: 1, range: range(1, 1, 12), colorScale: { minimum, maximum } };
    const bar = { editable: true, priority: 2, range: range(1, 2, 12),
        dataBar: { color: '#123456', minLength: 10, maxLength: 90 } };
    const { open, apply, field, posts, save } = await openWorkbook(t, [scale, bar], [bar], [bar]);
    open();
    field('midpoint', 'percentile');
    field('midpoint-value', '101');
    assert.ok(apply.disabled);
    field('midpoint-value', '65');
    field('maximum', 'num');
    field('maximum-value', '250');
    await save();
    assert.deepEqual(posts[0].edit.rule, { id: 1, colorScale: { minimum,
        midpoint: { kind: 'percentile', value: 65, color: '#FFEB84' },
        maximum: { kind: 'num', value: 250, color: '#008000' } } });
    open();
    field('min-length', '11.5');
    assert.ok(apply.disabled);
    field('min-length', '95');
    assert.ok(apply.disabled);
    field('max-length', '100');
    field('bar-color', '#fdf000');
    await save();
    assert.deepEqual(posts[1].edit.rule, { id: 2, dataBar: { minLength: 95, maxLength: 100, color: '#FDF000' } });
});

test('a replaced rule after a preliminary cell save blocks the pending edit even at the same priority', async t => {
    const { element, input, select, open, field, save, posts, apply } =
        await openWorkbook(t, [numeric], [{ ...numeric, comparison: { operator: 'lessThan', first: 3 } }]);
    element('value').focus();
    input(element('value'), 'Updated');
    select('L14');
    open();
    field('first', '4');
    await save();
    assert.equal(posts.length, 1);
    assert.equal(posts[0].changes[0].value, 'Updated');
    assert.match(element('structure-message').textContent, /range changed/);
    assert.equal(element('rule-first').value, '4');
    assert.ok(apply.disabled && element('remove-rule').disabled);
});

test('the cell context menu opens the matching rule and a conflict retains the original rule in recovery', async t => {
    const { document, grid, key, select, list, element, field, save, posts, panel } =
        await openWorkbook(t, [numeric, text], Response.json({}, { status: 409 }));
    select('H23');
    key(grid, 'ContextMenu');
    const item = [...document.querySelectorAll('[role="menuitem"]')].find(item => item.textContent === 'Manage conditional formatting rules');
    item.click();
    assert.equal(list.value, '7');
    field('priority', '1');
    element('rule-use-fill').click();
    await save();
    assert.deepEqual(posts[0].edit.rule, { id: 7, priority: 1, fill: '' });
    assert.ok(element('rule-text').matches(':disabled'));
    panel.querySelector('button[aria-controls="editor-recovery"]').click();
    const draft = element('editor-recovery').querySelector('textarea').value;
    assert.match(draft, /7 · H23 · Text equals "Resolve gaps"/);
    assert.match(draft, /priority: 1/);
});
