import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'workbook-client.js', 'workbook-charts.js', 'editor-session.js', 'workbook.js',
].map(readAsset));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const cell = (address, value, options) => ({ address, value, formula: null, rawType: 'string', readOnly: false, ...options });

async function open(t, cells, options = {}) {
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', '/api/workbooks/' + id), {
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
    window.TextEncoder = TextEncoder;
    window.fetch = async (_, { method }) => {
        assert.equal(method, 'GET');
        return Response.json({
            name: 'Workbook', version: 'v1', csrfToken: 'token', canEdit: true, canWrite: true,
            sheets: [{ name: 'Report', readOnly: false, readOnlyRanges: [], cells, ...options }],
        });
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(get('address').value, 'A1', get('notice-text').textContent);
    function press(target, key, modifiers) {
        const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers });
        target.dispatchEvent(event);
        return event.defaultPrevented;
    }
    function input(id, value, type = 'input') {
        get(id).value = value;
        get(id).dispatchEvent(new Event(type, { bubbles: true }));
    }
    return { window, grid, get, press, input };
}

test('preview and native printing use visible workbook data even at the opposite end of the grid', async t => {
    const { window, grid, get, press, input } = await open(t, [
        cell('A1', 'Report'), cell('B1', 'covered'), cell('C1', 'hidden column'), cell('A2', 'hidden row'),
        cell('DX10000', '0.25', { formula: '=1/4', calculated: true, resultType: 'number', rawType: 'formula',
            format: { numberFormat: 'percent', decimals: 0 } }),
    ], {
        layout: { columnWidths: { 3: 0 }, rowHeights: { 2: 0 },
            merges: [{ startRow: 1, startColumn: 1, endRow: 1, endColumn: 2 }] },
        charts: [{ start: { row: 3, column: 0, x: 0, y: 0 }, end: { row: 14, column: 6, x: 0, y: 0 },
            kind: 'line', title: 'Sales', labels: ['East'], series: [{ name: 'Sales', values: [5] }] }],
    });
    assert.equal(get('cell-DX10000'), null);
    get('print').click();
    const pages = get('print-pages');
    assert.ok(grid.closest('[inert]'));
    assertNoNode(get('print-back').closest('[inert]'));
    assert.equal(pages.childElementCount, 2);
    assert.deepEqual([...pages.querySelectorAll('.cell')].map(cell => cell.textContent), ['Report', '25%']);
    assert.ok(pages.querySelector('.workbook-chart svg'));
    input('print-scope', 'selection', 'change');
    input('print-orientation', 'landscape', 'change');
    assert.equal(pages.textContent, 'Report');
    let printed;
    window.print = () => {
        window.dispatchEvent(new window.Event('beforeprint'));
        printed = get('print-pages').textContent;
        window.dispatchEvent(new window.Event('afterprint'));
    };
    get('print-confirm').click();
    assert.equal(printed, 'Report');
    assert.ok(press(get('print-confirm'), 'Escape'));
    assert.equal(get('print-preview'), null);
    assertNoNode(grid.closest('[inert]'));
    assertSameNode(window.document.activeElement, grid);
    window.print();
    assert.match(printed, /25%/);
    assert.equal(get('print-preview'), null);
});

test('keyboard preview retains unsaved edits, selection and scroll, and direct print leaves the draft intact', async t => {
    const { window, grid, get, press, input } = await open(t, [cell('A1', 'Elsewhere')]);
    get('address').focus();
    input('address', 'C500');
    press(get('address'), 'Enter');
    const scroll = grid.scrollTop;
    assert.ok(scroll > 0);
    get('value').focus();
    input('value', 'Draft');
    window.dispatchEvent(new window.Event('beforeprint'));
    assert.match(get('print-pages').textContent, /Draft/);
    window.dispatchEvent(new window.Event('afterprint'));
    assert.equal(get('value').value, 'Draft');
    assert.ok(press(get('value'), 'p', { metaKey: true }));
    input('print-scope', 'selection', 'change');
    assert.equal(get('print-pages').textContent, 'Draft');
    get('print-back').click();
    assert.equal(get('address').value, 'C500');
    assert.equal(grid.scrollTop, scroll);
    assert.equal(get('value').value, 'Draft');
    assert.equal(get('undo').disabled, false);
});

test('Print selection starts the regular preview with just the highlighted range', async t => {
    const { get, grid, press, input } = await open(t, [cell('A1', 'Outside'), cell('B2', 'Inside'), cell('B3', 'Also inside')]);
    input('address', 'B2:B3');
    press(get('address'), 'Enter');
    get('print-selection').click();
    assert.equal(get('print-scope').value, 'selection');
    assert.equal(get('print-pages').textContent, 'InsideAlso inside');
    get('print-back').click();
    assertSameNode(grid.ownerDocument.activeElement, grid);
    assert.equal(get('address').value, 'B2:B3');
    get('print').click();
    assert.equal(get('print-pages').textContent, 'OutsideInsideAlso inside');
});

test('printing respects a personal filter and a disabled print command', async t => {
    const { get, press, input, grid } = await open(t, [cell('A1', 'City'), cell('A2', 'London'), cell('A3', 'Paris')]);
    get('address').focus();
    input('address', 'A1:A3');
    press(get('address'), 'Enter');
    get('filter-view').click();
    input('filter-search', 'London');
    get('filter-apply').click();
    assert.ok(press(grid, 'p', { ctrlKey: true }));
    assert.equal(get('print-pages').textContent, 'CityLondon');
    get('print-back').click();
    get('print').disabled = true;
    press(grid, 'p', { ctrlKey: true });
    assert.equal(get('print-preview'), null);
});

test('a pending calculation refreshes the preview without submitting another request', async t => {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const { window, get, input, press } = await open(t, [
        cell('A1', '1'), cell('B1', '2', { formula: '=A1*2', rawType: 'formula', calculated: true, resultType: 'number' }),
    ]);
    Object.assign(window, { setTimeout, clearTimeout });
    const requests = [];
    window.fetch = async url => {
        requests.push(new URL(url).pathname);
        return Response.json({ version: 'v1', sheets: [
            { name: 'Report', cells: [{ address: 'B1', value: '18', resultType: 'number' }] },
        ] });
    };
    get('value').focus();
    input('value', '9');
    press(get('value'), 'p', { ctrlKey: true });
    t.mock.timers.tick(200);
    await setImmediate();
    assert.deepEqual(requests, ['/api/workbooks/' + id + '/preview']);
    assert.deepEqual([...get('print-pages').querySelectorAll('.cell')].map(cell => cell.textContent), ['9', '18']);
});

test('excessive page counts disable printing without truncation and allow a smaller selection', async t => {
    const { get, input } = await open(t, Array.from({ length: 201 }, (_, i) => cell('A' + (i * 45 + 1), 'Item')));
    get('print').click();
    assert.equal(get('print-confirm').disabled, true);
    assert.equal(get('print-pages').childElementCount, 0);
    input('print-scope', 'selection', 'change');
    assert.equal(get('print-confirm').disabled, false);
    assert.equal(get('print-pages').textContent, 'Item');
});

test('orientation and scaling repaginate the same worksheet data', async t => {
    const { get, input } = await open(t, [cell('A1', 'Left'), cell('H1', 'Right')]);
    get('print').click();
    const pages = get('print-pages');
    input('print-scaling', 'actual', 'change');
    assert.equal(pages.childElementCount, 2);
    input('print-orientation', 'landscape', 'change');
    assert.equal(pages.childElementCount, 1);
    input('print-orientation', 'portrait', 'change');
    input('print-scaling', 'width', 'change');
    assert.equal(pages.childElementCount, 1);
    assert.equal(pages.textContent, 'LeftRight');
});

test('actual size moves overlapping cells with a chart that starts partway through B1', async t => {
    const { get, input } = await open(t, [cell('A1', 'Left'), cell('B1', 'Start'), cell('F1', 'End')], {
        charts: [{ start: { row: 0, column: 1, x: 20, y: 0 }, end: { row: 8, column: 5, x: 90, y: 0 },
            kind: 'line', title: 'Sales', labels: ['East'], series: [{ name: 'Sales', values: [5] }] }],
    });
    get('print').click();
    input('print-scaling', 'actual', 'change');
    const pages = get('print-pages');
    assert.equal(pages.childElementCount, 2);
    assert.equal(pages.firstElementChild.textContent, 'Left');
    const page = pages.lastElementChild;
    assert.deepEqual([...page.querySelectorAll('.cell')].map(cell => cell.textContent), ['Start', 'End']);
    assert.equal(page.querySelector('.workbook-chart').style.left, '20px');
    input('print-scaling', 'width', 'change');
    assert.equal(pages.childElementCount, 1);
});

test('a chart stays with its starting row unless their combined height exceeds the page', async t => {
    const { get, input } = await open(t, [cell('A1', 'Above'), cell('A2', 'Start')], {
        charts: [{ start: { row: 1, column: 0, x: 0, y: 8 }, end: { row: 37, column: 3, x: 0, y: 0 },
            kind: 'line', title: 'Sales', labels: ['East'], series: [{ name: 'Sales', values: [5] }] }],
    });
    get('print').click();
    input('print-scaling', 'actual', 'change');
    const pages = get('print-pages');
    assert.equal(pages.childElementCount, 2);
    assert.equal(pages.firstElementChild.textContent, 'Above');
    assert.equal(pages.lastElementChild.querySelector('.workbook-chart').style.top, '8px');
    input('print-orientation', 'landscape', 'change');
    assert.equal(pages.childElementCount, 2);
    assert.equal(pages.firstElementChild.textContent, 'AboveStart');
    assert.equal(pages.lastElementChild.querySelector('.workbook-chart').style.top, '0px');
});

test('print layout allows text across empty columns and grows wrapped rows before page breaks', async t => {
    const { grid, get, window } = await open(t, [
        cell('A1', 'A long unwrapped heading'), cell('D1', 'Next'),
        cell('A2', 'One long wrapped description', { appearanceId: 1 }), cell('A3', 'After'),
    ], { layout: { appearances: [{}, { wrap: true }] } });
    const rect = window.HTMLElement.prototype.getBoundingClientRect;
    window.HTMLElement.prototype.getBoundingClientRect = function () {
        if (this.matches('.axis-fit-row > .cell')) return new window.DOMRect(0, 0, 64, 80);
        return rect.call(this);
    };
    const original = get('cell-A2').style.height;
    get('print').click();
    const [heading, next, description, after] = get('print-pages').querySelectorAll('.cell');
    assert.equal(heading.style.width, next.style.left);
    assert.equal(description.style.height, '80px');
    assert.equal(parseFloat(after.style.top) - parseFloat(description.style.top), 80);
    get('print-back').click();
    assert.equal(get('cell-A2').style.height, original);
    assertSameNode(window.document.activeElement, grid);
});
