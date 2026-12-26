import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'workbook-client.js', 'workbook-charts.js',
    'editor-session.js', 'editor-menu.js', 'workbook.js',
].map(readAsset));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const sheetName = 'Planning';
const cell = (address, value, rawType = 'string', formula = null) =>
    ({ address, value, rawType, formula, readOnly: false });
const rect = (startRow, startColumn, endRow, endColumn) => ({ startRow, startColumn, endRow, endColumn });
const table = (name, range) => ({ name, range, header: true, showRowStripes: true });

async function openWorkbook(t, { cells = [], layout = {}, otherTables = [], responses = [] } = {}) {
    const url = '/api/workbooks/' + id;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    closeAfterTest(t, window);
    const { document, Event, KeyboardEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    const dialog = element('structure-dialog');
    const range = element('structureTableRange');
    const headers = element('structureTableHeaders');
    const name = element('structureTableName');
    const apply = element('structure-apply');
    const posts = [];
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
    window.fetch = async (_, { method, body }) => {
        if (method === 'POST') posts.push(JSON.parse(body));
        const response = responses[posts.length - 1];
        return Response.json({
            name: 'Workbook', canWrite: true, canEdit: true, version: 'v' + (posts.length + 1), csrfToken: 'token',
            sheets: [
                { name: sheetName, readOnly: false, cells, readOnlyRanges: [], layout, ...response?.sheet },
                { name: 'Archive', readOnly: false, cells: [], readOnlyRanges: [], layout: { tables: otherTables } },
            ],
            history: response?.history,
        });
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.ok(element('address').value, element('notice-text').textContent);

    function select(selection) {
        const address = element('address');
        address.focus();
        address.value = selection;
        address.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
        assert.equal(address.value, selection);
    }

    return {
        element, dialog, range, headers, name, apply, posts, select,
        key(key, target = grid, modifiers = {}) {
            return !target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers }));
        },
        open(selection) {
            select(selection);
            const button = document.querySelector('[data-structure-command="createTable"]');
            const panel = button.closest('.editor-tool-panel');
            if (panel?.hidden) document.querySelector(`button[data-tool-panel][aria-controls="${panel.id}"]`).click();
            assert.equal(button.disabled, false);
            button.click();
            assert.equal(dialog.open, true);
            assertSameNode(document.activeElement, range);
        },
        input(field, value) {
            field.value = value;
            field.dispatchEvent(new Event('input', { bubbles: true }));
        },
        edit(value) {
            const input = element('value');
            input.focus();
            input.value = value;
            input.dispatchEvent(new Event('input', { bubbles: true }));
        },
        error(field) { return element(field.id + 'Error').textContent; },
        warnsBeforeUnload() {
            const event = new Event('beforeunload', { cancelable: true });
            window.dispatchEvent(event);
            return event.defaultPrevented;
        },
    };
}

test('a blank selection suggests two rows and columns, and the edited range and header choice are posted', async t => {
    const workbook = await openWorkbook(t);
    const { range, headers, name, apply, posts, element } = workbook;
    workbook.open('C22');
    assert.equal(range.value, 'C22:D23');
    assert.equal(headers.checked, true);
    assert.equal(workbook.warnsBeforeUnload(), false);
    headers.click();
    assert.equal(workbook.warnsBeforeUnload(), true);
    headers.click();
    assert.equal(workbook.warnsBeforeUnload(), false);
    headers.click();
    workbook.input(range, ' $c$22 : $f$27 ');
    workbook.input(name, ' Sales_2026 ');
    assert.match(element('structure-help').textContent, /6 rows × 4 columns. All rows are table data/);
    apply.click();
    await setImmediate();
    assert.deepEqual(posts.map(post => post.edit), [
        { kind: 'createTable', sheet: sheetName, range: 'C22:F27', header: false, name: 'Sales_2026' },
    ]);
    assert.equal(element('address').value, 'C22');
});

test('a single populated cell picks up pending values, stops at blank bands, and respects the selection', async t => {
    const workbook = await openWorkbook(t, { cells: [
        cell('B2', 'Item'), cell('C2', 'Units'), cell('B3', 'Pen'), cell('D6', 'Separate'),
    ] });
    const { range, element } = workbook;
    workbook.select('C4');
    workbook.edit('Pencil');
    workbook.open('C3:C4');
    assert.equal(range.value, 'C3:C4');
    element('structure-cancel').click();
    workbook.open('C4');
    assert.equal(range.value, 'C4');
    element('structure-cancel').click();
    workbook.select('C3');
    workbook.edit('3');
    workbook.open('C4');
    assert.equal(range.value, 'B2:C4');
});

test('suggestions are bounded and a blank selection avoids data, merges, and grid overflow', async t => {
    const workbook = await openWorkbook(t, {
        cells: [
            ...Array.from({ length: 20 }, (_, i) => cell(String.fromCharCode(65 + i) + '1', 'Header ' + i)),
            ...Array.from({ length: 75 }, (_, i) => cell('A' + (i + 2), 'Value')),
            cell('D100', 'Keep separate'),
        ],
        layout: { merges: [rect(101, 3, 101, 4)] },
    });
    const { range, element } = workbook;
    for (const [selection, expected] of [['A1', 'A1:P64'], ['C100', 'C100'], ['DX10000', 'DX10000']]) {
        workbook.open(selection);
        assert.equal(range.value, expected);
        element('structure-cancel').click();
    }
});

test('invalid names and ranges get immediate feedback without posting', async t => {
    const workbook = await openWorkbook(t, {
        layout: { merges: [rect(8, 2, 8, 4)], tables: [table('Local', rect(22, 126, 28, 130))] },
        otherTables: [table('Inventory', rect(1, 1, 2, 2))],
    });
    const { name, range, apply, posts } = workbook;
    workbook.open('C22');
    for (const [value, message] of [
        ['my table', /cannot contain spaces/], ['R', /reserved/], ['c', /reserved/],
        ['XFD1048576', /cell reference/], ['R12C5', /cell reference/],
        ['inventory', /already exists/], ['1Thing', /start/i], ['Sales-2026', /only letters/i],
    ]) {
        workbook.input(name, value);
        assert.match(workbook.error(name), message);
        assert.equal(name.getAttribute('aria-invalid'), 'true');
        assert.equal(apply.disabled, true);
        apply.click();
    }
    workbook.input(name, 'XFE1');
    assert.equal(workbook.error(name), '');
    assert.equal(name.hasAttribute('aria-invalid'), false);
    for (const [value, message] of [
        ['Other!C22', /enter a cell or range/i], ['C22:E10001', /inside the sheet grid/],
        ['C22:C3', /top-left/], ['A7:C8', /merged cells/], ['DX22:DX25', /existing tables/],
    ]) {
        workbook.input(range, value);
        assert.match(workbook.error(range), message);
        assert.equal(apply.disabled, true);
        apply.click();
    }
    assert.deepEqual(posts, []);
    workbook.input(range, 'C22');
    assert.equal(apply.disabled, false);
});

test('header validation uses pending values, supports blank names, and clears when headers are disabled', async t => {
    const workbook = await openWorkbook(t, { cells: [
        cell('A1', 'Amount'), cell('B1', 'amount'), cell('C1', '6', 'number'),
        cell('D1', '1', 'formula', '=1'), cell('E1', 'x'.repeat(256)),
        cell('G2', '2', 'formula', '=Local[Units]'), cell('H1', 'City'), cell('I1', 'city'),
    ] });
    const { range, headers, apply, posts } = workbook;
    workbook.select('B1');
    workbook.edit('Other');
    workbook.open('A1:B2');
    assert.equal(apply.disabled, false);
    for (const [value, message] of [
        ['C1:C2', /C1 needs plain text/], ['D1:D2', /D1 needs plain text/], ['E1:E2', /255 characters/],
    ]) {
        workbook.input(range, value);
        assert.match(workbook.error(headers), message);
        assert.equal(apply.disabled, true);
    }
    workbook.input(range, 'H1:I2');
    const warning = workbook.element('structureTableHeaderRenames');
    assert.match(warning.textContent, /I1  "city" → "city2"/);
    assert.equal(warning.hidden, false);
    assert.equal(apply.disabled, false);
    headers.click();
    assert.equal(workbook.error(headers), '');
    assert.equal(apply.disabled, false);
    assert.equal(warning.hidden, true);
    workbook.input(range, 'G1:G2');
    assert.match(workbook.error(range), /G2 contains a formula/);
    assert.equal(apply.disabled, true);
    workbook.input(range, 'F1:F2');
    headers.click();
    assert.equal(workbook.error(headers), '');
    assert.equal(apply.disabled, false);
    assert.deepEqual(posts, []);
});

test('Ctrl+T previews the duplicate header, Enter creates the table, and Undo restores the original header', async t => {
    const cells = [cell('A1', 'a'), cell('B1', 'b'), cell('C1', 'b')];
    const workbook = await openWorkbook(t, { cells, responses: [
        { history: 'h2', sheet: { cells: [...cells.slice(0, 2), cell('C1', 'b2')],
            layout: { tables: [table('Table1', rect(1, 1, 2, 3))] } } },
        { history: 'h3', sheet: { cells } },
    ] });
    const { dialog, element, key, posts, range } = workbook;
    workbook.select('A1:C2');
    assert.equal(key('t', element('grid'), { ctrlKey: true }), true);
    assert.equal(dialog.open, true);
    assert.equal(range.value, 'A1:C2');
    assertSameNode(range.ownerDocument.activeElement, range);
    const warning = element('structureTableHeaderRenames');
    assert.equal(warning.hidden, false);
    assert.match(warning.textContent, /C1  "b" → "b2"/);
    assert.equal(posts.length, 0);

    assert.equal(key('Enter', range), true);
    await setImmediate();
    assert.equal(dialog.open, false);
    assert.deepEqual(posts[0], { version: 'v1', edit: { kind: 'createTable', sheet: sheetName, range: 'A1:C2',
        header: true, headerRenames: [{ address: 'C1', oldName: 'b', newName: 'b2' }] } });
    assert.equal(element('cell-C1').textContent, 'b2');
    assert.equal(element('undo').disabled, false);
    element('undo').click();
    await setImmediate();
    assert.deepEqual(posts[1], { version: 'v2', history: 'h2', restore: 'h2' });
    assert.equal(element('cell-C1').textContent, 'b');
});

test('header renames reserve later originals and blank names, and never rename a read-only cell', async t => {
    const long = 'x'.repeat(253) + '😀';
    const workbook = await openWorkbook(t, { cells: [
        cell('A1', 'a'), cell('B1', 'b'), cell('C1', 'B'), cell('D1', 'b2'),
        cell('F1', 'Column'), cell('G1', 'Column'), cell('H1', 'Column5'),
        cell('I1', long), cell('J1', long), cell('K1', 'b'), { ...cell('L1', 'b'), readOnly: true },
        cell('M1', 'Column'), cell('N1', 'Column'), cell('P1', 'Column2'),
    ] });
    workbook.open('A1:J2');
    const warning = workbook.element('structureTableHeaderRenames');
    assert.deepEqual(warning.textContent.split('\n').slice(1), [
        'C1  "B" → "B3"', 'G1  "Column" → "Column2"', `J1  "${long}" → "${'x'.repeat(253)}2"`,
    ]);
    workbook.input(workbook.range, 'M1:P2');
    assert.match(warning.textContent, /N1  "Column" → "Column4"/);
    workbook.input(workbook.range, 'K1:L2');
    assert.equal(warning.hidden, true);
    assert.match(workbook.error(workbook.headers), /L1 is read-only/);
    assert.equal(workbook.apply.disabled, true);
});
