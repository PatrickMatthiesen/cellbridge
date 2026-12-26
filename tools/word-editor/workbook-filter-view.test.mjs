import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [html, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'editor-commands.js', 'workbook-client.js',
    'workbook-charts.js', 'editor-session.js', 'workbook.js',
].map(readAsset));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const cell = (address, value, options = {}) => ({ address, value, formula: null, rawType: 'string', readOnly: false, ...options });
const data = [
    cell('A1', 'Item'), cell('B1', 'Team'), cell('A2', 'Pen'), cell('B2', 'Red'),
    cell('A3', 'Pad'), cell('B3', 'Blue'), cell('A4', 'Clip'), cell('B4', 'Red'),
    cell('A5', 'Case'), cell('A7', 'Other data'),
];

async function open(t, { cells = data, layout = {}, readOnly = false, responses = [] } = {}) {
    const { window } = new JSDOM(html.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', '/api/workbooks/' + id), {
        runScripts: 'outside-only', pretendToBeVisual: true, url: 'https://cellbridge.test/workbook/' + id,
    });
    closeAfterTest(t, window);
    const { document, KeyboardEvent, Event } = window;
    const get = id => document.getElementById(id);
    const grid = get('grid');
    document.documentElement.style.cssText = '--row-height:28px;--column-width:126px;--cell-font:14px;--row-header:46px';
    Object.defineProperties(grid, { clientWidth: { value: 520 }, clientHeight: { value: 250 } });
    grid.scrollTo = (left, top) => Object.assign(grid, { scrollLeft: left, scrollTop: top });
    window.ResizeObserver = class { observe() {} disconnect() {} };
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.TextEncoder = TextEncoder;
    window.Element.prototype.getClientRects = function () {
        return this.closest('[hidden]') ? [] : [new window.DOMRect(0, 0, 32, 32)];
    };
    const requests = [];
    window.fetch = async (_, { method, body }) => {
        requests.push({ method, body: body && JSON.parse(body) });
        const reply = method === 'POST' && responses.shift();
        if (reply instanceof Response) return reply;
        return Response.json({
            name: 'Workbook', canEdit: !readOnly, canWrite: !readOnly, version: 'v' + requests.length, csrfToken: 'token',
            history: reply ? 'h' + requests.length : undefined,
            sheets: [
                { name: 'Plan', cells, layout: reply || layout, readOnly, readOnlyRanges: [] },
                { name: 'Other', cells: [], layout: {}, readOnly, readOnlyRanges: [] },
            ],
        });
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.ok(get('address').value, get('notice-text').textContent);
    function press(target, key) {
        target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
    }
    function input(field, value, type = 'input') {
        field.value = value;
        field.dispatchEvent(new Event(type, { bubbles: true }));
    }
    return {
        document, grid, get, requests, press, input,
        clipboard(type, data = new Map()) {
            const event = new Event(type, { bubbles: true, cancelable: true });
            event.clipboardData = {
                types: [...data.keys()],
                setData: (key, value) => data.set(key, value),
                getData: key => data.get(key) ?? '',
            };
            grid.dispatchEvent(event);
            assert.ok(event.defaultPrevented);
            return data;
        },
        select(range) {
            get('address').focus();
            get('address').value = range;
            press(get('address'), 'Enter');
        },
        filter(value) {
            get('filter-view').click();
            assert.ok(get('filter-dialog').open, get('notice-text').textContent);
            input(get('filter-search'), value);
            get('filter-apply').click();
            assert.equal(get('filter-dialog').open, false);
        },
    };
}

test('worksheet AutoFilter arrows open the private view at the chosen column without changing selection', async t => {
    const autoFilter = { startRow: 6, startColumn: 1, endRow: 30, endColumn: 26 };
    const { document, get, grid, select, press, input, requests } = await open(t, {
        readOnly: true, layout: { autoFilter, frozenRows: 6 },
        cells: [cell('A5', 'Report'), cell('A6', 'Order'), cell('B6', 'Team'), cell('B7', 'Red'),
            cell('B8', 'Blue'), cell('B31', 'Outside')],
    });
    const { defaultView: window } = document;
    Object.defineProperty(window, 'innerWidth', { value: 390 });
    select('C7:D8');
    const arrow = get('cell-B6').querySelector('.filter-arrow');
    assert.ok(arrow.closest('.frozen-row'));
    assert.equal(get('cell-B6').textContent, 'Team');
    assertNoNode(get('cell-B7').querySelector('.filter-arrow'));
    assert.equal(get('set-auto-filter').disabled, true);
    assert.equal(get('remove-auto-filter').disabled, true);
    arrow.getBoundingClientRect = () => new window.DOMRect(360, 140, 18, 20);
    const panel = get('filter-dialog');
    panel.getBoundingClientRect = () => new window.DOMRect(0, 0, 320, 400);
    arrow.dispatchEvent(new window.MouseEvent('mousedown', { bubbles: true, cancelable: true }));
    arrow.click();
    assert.equal(panel.open, true);
    assert.equal(panel.style.left, '62px');
    assert.equal(panel.style.top, '165px');
    assert.equal(get('address').value, 'C7:D8');
    assert.equal(get('filter-range').textContent, 'A6:Z30');
    assert.equal(get('filter-column').value, '1');
    assert.equal(get('filter-column').selectedOptions[0].textContent, 'B · Team');
    assert.equal(get('filter-header').closest('label').hidden, true);
    assert.equal(get('filter-saved').hidden, false);
    assert.deepEqual([...get('filter-values').querySelectorAll('span')].map(node => node.textContent), ['(Blanks)', 'Blue', 'Red']);
    input(get('filter-search'), 'Blue');
    press(get('filter-search'), 'Escape');
    await setImmediate();
    assertSameNode(document.activeElement, grid);
    assert.equal(get('address').value, 'C7:D8');
    assert.ok(get('cell-B7'));
    select('B7');
    get('filter-view').click();
    assert.equal(get('filter-range').textContent, 'A6:Z30');
    input(get('filter-search'), 'Red');
    get('filter-apply').click();
    assert.equal(get('cell-B8'), null);
    assert.ok(get('cell-B31'));
    get('cell-A6').querySelector('.filter-arrow').click();
    assert.equal(get('filter-column').value, '0');
    get('filter-cancel').click();
    assert.equal(get('cell-B8'), null);
    get('filter-clear').click();
    select('B6:B8');
    get('filter-view').click();
    assert.equal(get('filter-range').textContent, 'B6:B8');
    assert.equal(get('filter-header').closest('label').hidden, false);
    assert.equal(get('filter-saved').hidden, true);
    assert.deepEqual(requests.map(request => request.method), ['GET']);
});

test('worksheet AutoFilter without edit capability still opens a fresh private view after a different range', async t => {
    const { get, select, filter, requests } = await open(t, {
        layout: { autoFilter: { startRow: 1, startColumn: 1, endRow: 4, endColumn: 2 } },
    });
    select('B1:B5');
    assert.equal(get('set-auto-filter').disabled, true);
    assert.equal(get('remove-auto-filter').disabled, true);
    filter('red');
    get('cell-B1').querySelector('.filter-arrow').click();
    assert.equal(get('filter-range').textContent, 'A1:B4');
    assert.equal(get('filter-all').checked, true);
    get('filter-cancel').click();
    assert.equal(get('cell-A3'), null);
    assert.equal(get('cell-A5'), null);
    assert.equal(requests.length, 1);
});

test('worksheet AutoFilter commands save only ranges and restore arrows and selection on undo and redo', async t => {
    const empty = { canEditAutoFilter: true };
    const added = { ...empty, autoFilter: { startRow: 1, startColumn: 1, endRow: 4, endColumn: 2 } };
    const replaced = { ...empty, autoFilter: { startRow: 2, startColumn: 2, endRow: 5, endColumn: 2 } };
    const { get, select, requests, document, grid } = await open(t, {
        layout: empty, responses: [added, replaced, empty, replaced, empty],
    });
    async function apply(id, kind, range) {
        get('editor-tab-data').click();
        assert.equal(get(id).disabled, false);
        assert.ok(get(id).getAttribute('aria-label').includes(range));
        get(id).click();
        await setImmediate();
        assert.equal(get('editor-tab-data').getAttribute('aria-selected'), 'true');
        assertSameNode(document.activeElement, grid);
        assert.deepEqual(requests.at(-1).body.edit, { kind, sheet: 'Plan', range });
    }
    assert.equal(get('set-auto-filter').disabled, true);
    assert.equal(get('remove-auto-filter').hidden, true);
    select('A1:B4');
    await apply('set-auto-filter', 'setAutoFilter', 'A1:B4');
    assert.equal(document.querySelectorAll('.filter-arrow').length, 2);
    assert.equal(get('set-auto-filter').disabled, true);
    assert.equal(get('address').value, 'A1:B4');
    select('B2:B5');
    assert.match(get('set-auto-filter').getAttribute('aria-label'), /Replace/);
    await apply('set-auto-filter', 'setAutoFilter', 'B2:B5');
    assert.equal(document.querySelectorAll('.filter-arrow').length, 1);
    assert.ok(get('cell-B2').querySelector('.filter-arrow'));
    select('C3');
    await apply('remove-auto-filter', 'removeAutoFilter', 'B2:B5');
    assertNoNode(document.querySelector('.filter-arrow'));
    get('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1).body, { version: 'v4', history: 'h4', restore: 'h4' });
    assert.ok(get('cell-B2').querySelector('.filter-arrow'));
    assert.equal(get('address').value, 'C3');
    get('redo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1).body, { version: 'v5', history: 'h5', restore: 'h5' });
    assertNoNode(document.querySelector('.filter-arrow'));
    assert.equal(get('address').value, 'C3');
});

test('worksheet AutoFilter errors preserve the saved range, header editing and private choices', async t => {
    const layout = { canEditAutoFilter: true, autoFilter: { startRow: 1, startColumn: 1, endRow: 4, endColumn: 2 } };
    const { get, select, requests, grid, press, input } = await open(t, {
        layout, responses: [Response.json({ error: 'Choose a range without hidden rows.' }, { status: 422 })],
    });
    select('A2:B5');
    get('editor-tab-data').click();
    get('set-auto-filter').click();
    await setImmediate();
    assert.match(get('notice-text').textContent, /without hidden rows/);
    assert.equal(get('address').value, 'A2:B5');
    assert.equal(get('undo').disabled, true);
    assert.ok(get('cell-B1').querySelector('.filter-arrow'));
    select('B1');
    assert.ok(get('fill-handle').classList.contains('beside-filter'));
    grid.dispatchEvent(new grid.ownerDocument.defaultView.KeyboardEvent('keydown', {
        key: 'ArrowDown', altKey: true, bubbles: true, cancelable: true,
    }));
    assert.equal(get('filter-range').textContent, 'A1:B4');
    input(get('filter-search'), 'Blue');
    get('filter-apply').click();
    assert.equal(get('cell-A2'), null);
    assert.equal(get('remove-auto-filter').disabled, true);
    get('value').focus();
    input(get('value'), 'Group');
    press(get('value'), 'Enter');
    get('save').click();
    await setImmediate();
    assert.deepEqual(requests[2].body.changes.map(change => change.address), ['B1']);
    assert.doesNotMatch(JSON.stringify(requests[2].body), /filter|rowHeights|Blue/i);
    assert.ok(get('cell-B1').querySelector('.filter-arrow'));
    assert.equal(get('cell-A2'), null);
});

test('Filter view opens from command search, detects a region and only changes the local grid', async t => {
    const { document, grid, get, select, press, input, requests } = await open(t, {
        readOnly: true, layout: { frozenRows: 1, columnWidths: { 1: 18, 3: 0 }, rowHeights: { 2: 24, 4: 0 } },
    });
    const height = parseFloat(get('sheet').style.height);
    const width = get('cell-A1').style.width;
    select('A3');
    document.querySelector('.editor-command-trigger').click();
    const search = document.querySelector('.editor-command-input');
    input(search, 'filter view');
    press(search, 'Enter');
    assert.equal(get('filter-dialog').open, true);
    assert.equal(get('filter-dialog').dataset.editorPanel, '');
    assertSameNode(document.activeElement, get('filter-search'));
    assert.equal(get('filter-range').textContent, 'A1:B5');
    assert.match(get('filter-help').textContent, /never saved or exported/);
    input(get('filter-column'), '1', 'change');
    assert.deepEqual([...get('filter-values').querySelectorAll('span')].map(node => node.textContent), ['(Blanks)', 'Blue', 'Red']);
    input(get('filter-search'), 'reD');
    get('filter-apply').click();
    await setImmediate();
    assertSameNode(document.activeElement, grid);
    assert.equal(get('filter-view').getAttribute('aria-pressed'), 'true');
    assert.match(get('filter-clear').textContent, /1 of 3/);
    assert.equal(get('cell-A1').style.width, width);
    assert.ok(get('cell-A1').closest('.frozen-row'));
    assert.ok(get('cell-A2'));
    assert.equal(get('cell-A3'), null);
    assert.equal(get('cell-A4'), null);
    assert.equal(get('cell-A5'), null);
    assert.ok(get('cell-A7'));
    assert.equal(get('cell-C2'), null);
    assert.equal(parseFloat(get('sheet').style.height), height - 40);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A2');
    press(grid, 'ArrowDown');
    assert.equal(get('address').value, 'A6');
    get('zoom-in').click();
    assert.equal(get('cell-A3'), null);
    get('filter-view').click();
    get('filter-all').click();
    press(get('filter-search'), 'Escape');
    await setImmediate();
    assert.equal(get('filter-dialog').open, false);
    assert.equal(get('cell-A3'), null);
    get('filter-clear').click();
    assert.ok(get('cell-A3'));
    assert.equal(get('cell-A4'), null);
    assert.equal(get('filter-clear').hidden, true);
    assert.equal(get('save').disabled, true);
    assert.equal(get('undo').disabled, true);
    assert.deepEqual(requests.map(r => r.method), ['GET']);
});

test('a table bounds the list, explicit selections take priority and blanks are selectable', async t => {
    const range = { startRow: 1, startColumn: 1, endRow: 4, endColumn: 2 };
    const { get, select, filter, requests } = await open(t, { layout: {
        tables: [{ name: 'Tasks', range, header: true, showRowStripes: false }],
    } });
    select('B3');
    filter('blue');
    assert.ok(get('cell-A1'));
    assert.equal(get('cell-A2'), null);
    assert.ok(get('cell-A5'));
    get('filter-view').click();
    assert.equal(get('filter-range').textContent, 'A1:B4');
    get('filter-reset').click();
    select('B1:B5');
    get('filter-view').click();
    assert.equal(get('filter-range').textContent, 'B1:B5');
    get('filter-all').click();
    assert.ok(get('filter-apply').disabled);
    get('filter-values').querySelector('input').click();
    get('filter-apply').click();
    assert.ok(get('cell-A1'));
    assert.equal(get('cell-A3'), null);
    assert.ok(get('cell-A5'));
    get('sheets').lastElementChild.click();
    assert.equal(get('filter-clear').hidden, true);
    get('sheets').firstElementChild.click();
    assert.ok(get('cell-A3'));
    assert.equal(requests.length, 1);
});

test('filter on formatted formula results without requesting calculation or changing the formula', async t => {
    const { get, filter, select, requests } = await open(t, { cells: [
        cell('A1', 'Rate'), cell('A2', '0.5', { formula: '=1/2', calculated: true, resultType: 'number',
            format: { numberFormat: 'percent', decimals: 0 } }), cell('A3', '0.5'),
    ] });
    filter('50%');
    select('A2');
    assert.equal(get('value').value, '=1/2');
    assert.equal(get('cell-A3'), null);
    assert.equal(requests.length, 1);
});

test('large columns page their checkboxes and search all values including the last row', async t => {
    const cells = Array.from({ length: 10000 }, (_, i) => cell('A' + (i + 1), 'Item ' + i));
    const { get, input, requests } = await open(t, { cells });
    get('filter-view').click();
    assert.equal(get('filter-range').textContent, 'A1:A10000');
    assert.equal(get('filter-values').childElementCount, 100);
    get('filter-next').click();
    assert.equal(get('filter-page').textContent, '101–200 of 9999');
    input(get('filter-search'), 'none');
    assert.ok(get('filter-apply').disabled);
    input(get('filter-search'), 'Item 9999');
    assert.equal(get('filter-values').childElementCount, 1);
    get('filter-apply').click();
    assert.ok(get('cell-A1'));
    assert.ok(get('cell-A10000'));
    assert.equal(get('cell-A2'), null);
    assert.equal(requests.length, 1);
});

test('block writes across hidden rows and structural changes, keep visible edits and undo available', async t => {
    const { document, get, grid, press, select, filter, input, requests } = await open(t);
    select('B2');
    filter('red');
    assert.ok(get('rule-tools-button').disabled);
    assert.ok(document.querySelector('[data-structure-command="addRule"]').disabled);
    assert.equal(get('filter-clear').disabled, false);
    get('hyperlink').click();
    input(get('hyperlink-url'), 'https://example.test/');
    assert.ok(get('filter-clear').disabled);
    assert.equal(get('filter-clear').title, 'Finish the open dialog first.');
    assert.ok(get('sheets').lastElementChild.disabled);
    assert.ok(get('add-sheet').disabled);
    input(get('hyperlink-url'), '');
    assert.equal(get('filter-clear').disabled, false);
    assert.equal(get('sheets').lastElementChild.disabled, false);
    assert.equal(get('add-sheet').disabled, false);
    get('structure-cancel').click();
    select('A2:A4');
    get('bold').click();
    assert.match(get('notice-text').textContent, /filter view/);
    get('structure').click();
    document.querySelector('[data-structure-command="deleteRow"]').click();
    await setImmediate();
    assert.match(get('notice-text').textContent, /filter view/);
    assert.ok(get('undo').disabled);
    assert.equal(requests.length, 1);
    select('B2');
    const bar = get('value');
    bar.focus();
    input(bar, 'Green');
    press(bar, 'Enter');
    await setImmediate();
    assert.equal(get('cell-A2'), null);
    assert.equal(get('address').value, 'B4');
    assert.equal(get('undo').disabled, false);
    get('undo').click();
    assert.equal(get('filter-clear').hidden, true);
    assert.equal(get('rule-tools-button').disabled, false);
    select('B2');
    assert.equal(bar.value, 'Red');
    assert.equal(get('save').disabled, true);
    assertSameNode(document.activeElement, grid);
    assert.equal(requests.length, 1);
});

test('copy skips filtered rows and keeps the original row of each formula when pasting', async t => {
    const { get, select, filter, clipboard, requests } = await open(t, { cells: [
        ...data, cell('C1', 'Formula'), cell('C2', 'Pen', { formula: '=A2', resultType: 'text', calculated: true }),
        cell('C3', 'Hidden'), cell('C4', 'Clip', { formula: '=A4', resultType: 'text', calculated: true }),
    ] });
    select('B2');
    filter('Red');
    select('C2:C4');
    const copy = clipboard('copy');
    assert.equal(copy.get('text/plain'), '=A2\r\n=A4');
    assert.doesNotMatch(copy.get('text/html'), /Hidden/);
    select('D2');
    clipboard('paste', copy);
    assert.equal(get('undo').disabled, true);
    select('D7');
    clipboard('paste', copy);
    select('D8');
    assert.equal(get('value').value, '=B8');
    assert.equal(requests.length, 1);
});

test('filtered clipboard, paste and summary omit rows already hidden in the workbook', async t => {
    const { get, select, filter, clipboard } = await open(t, { layout: { rowHeights: { 3: 0 } } });
    select('B2');
    filter('Red');
    select('A2:A4');
    assert.equal(get('summary').textContent, 'Count: 2');
    const copy = clipboard('copy');
    assert.equal(copy.get('text/plain'), 'Pen\r\nClip');
    assert.doesNotMatch(copy.get('text/html'), /Pad/);
    select('D7');
    clipboard('paste', copy);
    select('D8');
    assert.equal(get('value').value, 'Clip');
});

for (const command of ['paste-cells', 'bold']) {
    test(command + ' cannot target the header when finishing an edit hides the only matching row', async t => {
        const { get, select, filter, clipboard, input, requests } = await open(t);
        select('B3');
        filter('Blue');
        select('A3');
        clipboard('copy');
        select('B3');
        get('value').focus();
        input(get('value'), 'Green');
        get(command).click();
        assert.equal(get('cell-B3'), null);
        assert.match(get('notice-text').textContent, /no longer matches/);
        get('save').click();
        await setImmediate();
        assert.deepEqual(requests[1].body.changes.map(change => change.address), ['B3']);
    });
}

test('only the single edited cell reaches Save and the personal filter survives the response', async t => {
    const { get, select, filter, input, press, requests } = await open(t);
    select('B2');
    filter('red');
    select('A2');
    get('value').focus();
    input(get('value'), 'Ink');
    press(get('value'), 'Enter');
    get('save').click();
    await setImmediate();
    assert.equal(requests.length, 2);
    const { body } = requests[1];
    assert.deepEqual(body.changes.map(change => change.address), ['A2']);
    assert.doesNotMatch(JSON.stringify(body), /filter|rowHeights/i);
    assert.equal(get('filter-clear').hidden, false);
    assert.equal(get('cell-A3'), null);
});

test('fitting a column in a private view saves its width without committing or clearing the filter', async t => {
    const { document, get, select, filter, requests } = await open(t, {
        layout: { columnWidths: { 1: 20 } }, responses: [{ columnWidths: { 1: 9.15 } }],
    });
    select('B2');
    filter('red');
    const divider = document.querySelector('.axis-divider[data-axis="column"][data-index="0"]');
    divider.dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    get('save').click();
    await setImmediate();
    assert.equal(requests.length, 2);
    assert.deepEqual(requests[1].body, {
        version: 'v1', changes: [], dimensions: [{ sheet: 'Plan', axis: 'column', index: 1, size: 9.15 }],
    });
    assert.equal(get('filter-clear').hidden, false);
    assert.equal(get('cell-A3'), null);
});

test('unsupported ranges explain why filtering is unavailable', async t => {
    const { get, select, requests } = await open(t, { layout: {
        merges: [{ startRow: 2, startColumn: 1, endRow: 2, endColumn: 2 }],
    } });
    select('A1:B4');
    get('filter-view').click();
    assert.match(get('notice-text').textContent, /merged cells/);
    select('J9');
    get('filter-view').click();
    assert.match(get('notice-text').textContent, /at least two rows/);
    assert.equal(get('filter-dialog').open, false);
    assert.equal(requests.length, 1);
});

const arrows = {
    canEditAutoFilter: true, canEditAutoFilterCriteria: true,
    autoFilter: { startRow: 1, startColumn: 1, endRow: 5, endColumn: 2 },
};
const red = { column: 2, values: ['Red'], includeBlanks: false };
const pen = { column: 1, values: ['Pen'], includeBlanks: false };
const redOnly = { ...arrows, canEditAutoFilter: false, autoFilterCriteria: [red], rowHeights: { 3: 0, 5: 0 } };
const both = { ...redOnly, autoFilterCriteria: [pen, red], rowHeights: { 3: 0, 4: 0, 5: 0 } };

function choices(get) {
    return [...get('filter-values').querySelectorAll('label')].map(label => [
        label.querySelector('span').textContent, label.querySelector('input').checked, Number(label.querySelector('small').textContent),
    ]);
}

test('the toolbar defaults to private and can save new arrows with raw numbers and blanks in one edit', async t => {
    const autoFilter = { startRow: 3, startColumn: 3, endRow: 7, endColumn: 4 };
    const filter = { column: 4, values: ['0.5000'], includeBlanks: true };
    const { get, input, select, requests } = await open(t, {
        layout: { canEditAutoFilterCriteria: true, canEditAutoFilter: true },
        cells: [cell('C3', 'Team'), cell('D3', 'Rate'),
            cell('D4', '0.5000', { rawType: 'number', format: { numberFormat: 'percent', decimals: 0 } }),
            cell('D5', '1', { rawType: 'boolean' }), cell('D6', '')],
        responses: [{ autoFilter, canEditAutoFilterCriteria: true, autoFilterCriteria: [filter], rowHeights: { 5: 0 } }],
    });
    select('C3:D7');
    get('filter-view').click();
    assert.equal(get('filter-personal').checked, true);
    assert.equal(get('filter-scope').hidden, false);
    input(get('filter-column'), '3', 'change');
    assert.ok(choices(get).some(([label]) => label === '50%'));
    get('filter-header').click();
    assert.equal(get('filter-workbook').disabled, true);
    get('filter-header').click();
    get('filter-workbook').click();
    assert.equal(get('filter-header').closest('label').hidden, true);
    assert.deepEqual(choices(get), [['(Blanks)', true, 2], ['0.5000', true, 1], ['1', true, 1]]);
    assert.equal(get('filter-apply').disabled, true);
    get('filter-values').lastElementChild.querySelector('input').click();
    assert.equal(get('filter-apply').textContent, 'Save filter');
    get('filter-apply').click();
    await setImmediate();
    assert.equal(requests.length, 2);
    assert.deepEqual(requests[1].body.edit, { kind: 'setAutoFilterCriteria', sheet: 'Plan', range: 'C3:D7', filter });
    assert.ok(get('cell-C3').querySelector('.filter-arrow:not(.is-filtered)'));
    assert.ok(get('cell-D3').querySelector('.filter-arrow.is-filtered'));
    assert.equal(get('cell-D5'), null);
    get('cell-D3').querySelector('.filter-arrow').click();
    assert.deepEqual(choices(get), [['(Blanks)', true, 2], ['0.5000', true, 1], ['1', false, 1]]);
    assert.equal(get('filter-apply').disabled, true);
});

test('saved filters show hidden values, add a second column and clear one or all without removing arrows', async t => {
    const { get, grid, select, input, requests, document } = await open(t, {
        layout: redOnly, responses: [both, redOnly, arrows, both, arrows],
    });
    select('A1');
    assert.equal(get('remove-auto-filter').disabled, true);
    assert.equal(get('clear-auto-filter-criteria').disabled, false);
    const arrow = get('cell-B1').querySelector('.filter-arrow');
    assert.match(arrow.getAttribute('aria-label'), /Saved filter active/);
    arrow.click();
    assert.equal(get('filter-workbook').checked, true);
    assert.deepEqual(choices(get), [['(Blanks)', false, 1], ['Blue', false, 1], ['Red', true, 2]]);
    assert.equal(get('filter-apply').disabled, true);
    get('filter-personal').click();
    assert.deepEqual(choices(get), [['Red', true, 2]]);
    assert.equal(get('filter-clears').hidden, true);
    get('filter-cancel').click();
    grid.dispatchEvent(new document.defaultView.KeyboardEvent('keydown', {
        key: 'ArrowDown', altKey: true, bubbles: true, cancelable: true,
    }));
    assert.equal(get('filter-workbook').checked, true);
    assert.deepEqual(choices(get).map(([label]) => label), ['Case', 'Clip', 'Pad', 'Pen']);
    assert.equal(get('filter-clear-column').hidden, true);
    input(get('filter-search'), 'Pen');
    get('filter-apply').click();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'setAutoFilterCriteria', sheet: 'Plan', range: 'A1:B5', filter: pen });
    assert.equal(document.querySelectorAll('.filter-arrow.is-filtered').length, 2);
    assert.equal(get('cell-A4'), null);
    get('cell-A1').querySelector('.filter-arrow').click();
    assert.equal(get('filter-clear-column').hidden, false);
    get('filter-clear-column').click();
    await setImmediate();
    const clear = { kind: 'clearAutoFilterCriteria', sheet: 'Plan', range: 'A1:B5' };
    assert.deepEqual(requests[2].body.edit, { ...clear, filter: { column: 1, values: [], includeBlanks: false } });
    assert.ok(get('cell-A4'));
    assert.equal(get('cell-A3'), null);
    get('cell-A1').querySelector('.filter-arrow').click();
    get('filter-clear-saved').click();
    await setImmediate();
    assert.deepEqual(requests[3].body.edit, clear);
    assert.equal(document.querySelectorAll('.filter-arrow.is-filtered').length, 0);
    assert.equal(document.querySelectorAll('.filter-arrow').length, 2);
    assert.ok(get('cell-A3'));
    assert.equal(get('clear-auto-filter-criteria').hidden, true);
    get('undo').click();
    await setImmediate();
    assert.deepEqual(requests[4].body, { version: 'v4', history: 'h4', restore: 'h4' });
    assert.equal(document.querySelectorAll('.filter-arrow.is-filtered').length, 2);
    get('editor-tab-data').click();
    get('clear-auto-filter-criteria').click();
    await setImmediate();
    assert.deepEqual(requests[5].body.edit, clear);
    assert.equal(document.querySelectorAll('.filter-arrow').length, 2);
    assertSameNode(document.activeElement, grid);
});

test('search, cancel, private views and mismatched ranges never change saved filters', async t => {
    const { get, input, requests, press, select } = await open(t, { layout: redOnly });
    select('A2');
    get('cell-B1').querySelector('.filter-arrow').click();
    input(get('filter-search'), 'Blue');
    assert.equal(get('filter-apply').type, 'button');
    press(get('filter-search'), 'Enter');
    get('filter-form').requestSubmit();
    assert.equal(get('filter-dialog').open, true);
    press(get('filter-search'), 'Escape');
    assert.equal(get('address').value, 'A2');
    select('A1:A4');
    get('filter-view').click();
    assert.equal(get('filter-scope').hidden, true);
    assert.equal(get('filter-workbook').disabled, true);
    input(get('filter-search'), 'Pen');
    get('filter-apply').click();
    assert.equal(get('cell-A4'), null);
    assert.equal(get('clear-auto-filter-criteria').disabled, true);
    get('cell-B1').querySelector('.filter-arrow').click();
    assert.equal(get('filter-personal').checked, true);
    assert.equal(get('filter-workbook').disabled, true);
    assert.match(get('filter-help').textContent, /Clear your view/);
    get('filter-reset').click();
    assert.ok(get('cell-A4'));
    assert.equal(get('cell-A3'), null);
    assert.equal(requests.length, 1);
});

test('a formula anywhere in the column keeps filtering private, even when hidden by another filter', async t => {
    const { get, requests, input } = await open(t, {
        layout: redOnly,
        cells: [...data.filter(item => item.address !== 'A3'), cell('A3', '2', { rawType: 'formula', formula: '=1+1' })],
    });
    get('cell-A1').querySelector('.filter-arrow').click();
    assert.equal(get('filter-workbook').disabled, true);
    assert.equal(get('filter-personal').checked, true);
    assert.match(get('filter-help').textContent, /formulas/);
    input(get('filter-search'), 'Pen');
    get('filter-apply').click();
    assert.equal(get('cell-A4'), null);
    assert.ok(get('cell-A2'));
    assert.equal(requests.length, 1);
});

test('a failed save leaves the original saved choices, selection and hidden rows intact', async t => {
    const { get, input, select, requests } = await open(t, {
        layout: redOnly, responses: [Response.json({ error: 'Choose fewer values.' }, { status: 422 })],
    });
    select('A2');
    get('cell-B1').querySelector('.filter-arrow').click();
    input(get('filter-search'), 'Blanks');
    get('filter-apply').click();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit.filter, { column: 2, values: [], includeBlanks: true });
    assert.match(get('notice-text').textContent, /Choose fewer values/);
    assert.equal(get('undo').disabled, true);
    assert.equal(get('address').value, 'A2');
    assert.equal(get('cell-B3'), null);
    get('cell-B1').querySelector('.filter-arrow').click();
    assert.deepEqual(choices(get), [['(Blanks)', false, 1], ['Blue', false, 1], ['Red', true, 2]]);
});

test('saving a filter flushes an edited value first and stops if the cell save fails', async t => {
    const { get, input, select, requests } = await open(t, {
        layout: arrows, responses: [Response.json({ error: 'Fix the pending cell.' }, { status: 422 })],
    });
    select('B2');
    get('value').focus();
    input(get('value'), 'Green');
    get('cell-B1').querySelector('.filter-arrow').click();
    assert.ok(choices(get).some(([label]) => label === 'Green'));
    input(get('filter-search'), 'Green');
    get('filter-apply').click();
    await setImmediate();
    assert.deepEqual(requests[1].body.changes.map(({ address, value }) => [address, value]), [['B2', 'Green']]);
    assert.equal(requests.length, 2);
    assert.match(get('notice-text').textContent, /Fix the pending cell/);
    assert.equal(get('value').value, 'Green');
    assert.equal(get('save').disabled, false);
    assertNoNode(get('cell-B1').querySelector('.is-filtered'));
});

test('excessive saved criteria can be narrowed without losing the open menu or posting', async t => {
    const cells = [cell('A1', 'Codes'), ...Array.from({ length: 10 }, (_, i) =>
        cell('A' + (i + 2), i + 'x'.repeat(30000)))];
    const { get, input, requests } = await open(t, {
        cells, layout: { canEditAutoFilterCriteria: true },
    });
    get('filter-view').click();
    get('filter-workbook').click();
    get('filter-values').firstElementChild.querySelector('input').click();
    get('filter-apply').click();
    assert.match(get('filter-message').textContent, /262,144/);
    assert.equal(get('filter-dialog').open, true);
    assert.equal(requests.length, 1);
    input(get('filter-search'), '1x');
    assert.equal(get('filter-message').hidden, true);
    get('filter-apply').click();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit.filter.values, [cells[2].value]);
});

test('a later formula still allows clearing the saved column without saving any formula result', async t => {
    const { get, requests } = await open(t, {
        layout: both, responses: [redOnly],
        cells: [...data.filter(item => item.address !== 'A3'), cell('A3', '2', { rawType: 'formula', formula: '=1+1' })],
    });
    get('cell-A1').querySelector('.filter-arrow').click();
    assert.equal(get('filter-clear-column').hidden, false);
    assert.equal(get('filter-apply').hidden, true);
    assert.equal(get('filter-search').hidden, true);
    get('filter-personal').click();
    assert.equal(get('filter-search').hidden, false);
    assert.deepEqual(choices(get), [['Pen', true, 1]]);
    get('filter-workbook').click();
    get('filter-clear-column').click();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, {
        kind: 'clearAutoFilterCriteria', sheet: 'Plan', range: 'A1:B5',
        filter: { column: 1, values: [], includeBlanks: false },
    });
    assert.ok(get('cell-B1').querySelector('.filter-arrow.is-filtered'));
});
