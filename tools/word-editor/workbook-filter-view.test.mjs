import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [html, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'editor-commands.js', 'workbook-client.js', 'workbook-summary.js',
    'workbook-charts.js', 'editor-session.js', 'workbook.js',
].map(file => readFile(new URL(file, assets), 'utf8')));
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
    t.after(() => window.close());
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
    assert.equal(get('cell-B7').querySelector('.filter-arrow'), null);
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
    assert.equal(document.activeElement, grid);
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
        get('view-tools-button').click();
        assert.equal(get(id).disabled, false);
        assert.ok(get(id).textContent.includes(range));
        get(id).click();
        await setImmediate();
        assert.equal(get('view-tools').hidden, true);
        assert.equal(document.activeElement, grid);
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
    assert.match(get('set-auto-filter').textContent, /Replace/);
    await apply('set-auto-filter', 'setAutoFilter', 'B2:B5');
    assert.equal(document.querySelectorAll('.filter-arrow').length, 1);
    assert.ok(get('cell-B2').querySelector('.filter-arrow'));
    select('C3');
    await apply('remove-auto-filter', 'removeAutoFilter', 'B2:B5');
    assert.equal(document.querySelector('.filter-arrow'), null);
    get('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1).body, { version: 'v4', history: 'h4', restore: 'h4' });
    assert.ok(get('cell-B2').querySelector('.filter-arrow'));
    assert.equal(get('address').value, 'C3');
    get('redo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1).body, { version: 'v5', history: 'h5', restore: 'h5' });
    assert.equal(document.querySelector('.filter-arrow'), null);
    assert.equal(get('address').value, 'C3');
});

test('worksheet AutoFilter errors preserve the saved range, header editing and private choices', async t => {
    const layout = { canEditAutoFilter: true, autoFilter: { startRow: 1, startColumn: 1, endRow: 4, endColumn: 2 } };
    const { get, select, requests, grid, press, input } = await open(t, {
        layout, responses: [Response.json({ error: 'Choose a range without hidden rows.' }, { status: 422 })],
    });
    select('A2:B5');
    get('view-tools-button').click();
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
    assert.equal(document.activeElement, get('filter-search'));
    assert.equal(get('filter-range').textContent, 'A1:B5');
    assert.match(get('filter-help').textContent, /never saved or exported/);
    input(get('filter-column'), '1', 'change');
    assert.deepEqual([...get('filter-values').querySelectorAll('span')].map(node => node.textContent), ['(Blanks)', 'Blue', 'Red']);
    input(get('filter-search'), 'reD');
    get('filter-apply').click();
    await setImmediate();
    assert.equal(document.activeElement, grid);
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
    select('B2');
    assert.equal(bar.value, 'Red');
    assert.equal(get('save').disabled, true);
    assert.equal(document.activeElement, grid);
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
