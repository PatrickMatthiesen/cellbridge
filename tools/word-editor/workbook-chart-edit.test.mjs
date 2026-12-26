import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'editor-colors.js', 'workbook-client.js', 'workbook-charts.js',
    'editor-session.js', 'editor-menu.js', 'workbook.js',
].map(readAsset));
const documentId = '19e24826-d120-4747-9e4b-c67676760c17';
const sheet = 'Dashboard';
const chart = {
    id: 'opaque#2:abc', kind: 'bar', title: null, legend: true, reverseCategories: true,
    start: { row: 1, column: 1, x: 0, y: 0 }, end: { row: 14, column: 6, x: 0, y: 0 },
    categorySource: { sheet: 'Stations', range: 'A7:A8' }, labels: ['East', 'West'],
    series: [
        { name: 'Planned load', values: [50, 75], color: '#CC8811', source: { sheet: 'Stations', range: 'B7:B8' } },
        { name: 'Capacity', values: [80, 90], color: null, source: { sheet: 'Stations', range: 'C7:C8' } },
    ],
};

async function openWorkbook(t, charts = [chart], saved = charts) {
    const url = '/api/workbooks/' + documentId;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', documentId).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + documentId, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    closeAfterTest(t, window);
    const { document, Event, KeyboardEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    const posts = [];
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 400 } });
    grid.scrollTo = () => {};
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} disconnect() {} };
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.Element.prototype.getClientRects = function () {
        return this.closest('[hidden], [inert]') ? [] : [new window.DOMRect(0, 0, 32, 32)];
    };
    window.HTMLDialogElement.prototype.showModal = () => assert.fail('Chart tools must stay non-modal');
    window.HTMLDialogElement.prototype.close = function () {
        this.open = false;
        this.dispatchEvent(new Event('close'));
    };
    window.fetch = async (_, { method, body }) => {
        if (method === 'POST') posts.push(JSON.parse(body));
        return Response.json({
            name: 'Workbook', canWrite: true, canEdit: true, version: 'v' + (posts.length + 1), csrfToken: 'token',
            sheets: [
                { name: sheet, readOnly: false, cells: [], readOnlyRanges: [], charts: posts.length ? saved : charts },
                { name: 'Stations', readOnly: false, cells: [], readOnlyRanges: [] },
            ],
        });
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('address').value, 'A1', element('notice-text').textContent);
    return {
        document, window, element, posts,
        panel: element('worksheet-inspector'), apply: element('inspector-apply'),
        change(id, value) {
            const field = element(id);
            field.value = value;
            field.dispatchEvent(new Event('input', { bubbles: true }));
        },
        key(target, key) { target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })); },
    };
}

test('F2 edits an untitled bar chart beside the plot, sending only changed fields', async t => {
    const { document, element, change, key, posts, panel, apply } = await openWorkbook(t, [chart],
        [{ ...chart, title: 'Stations', legend: false }]);
    const frame = document.querySelector('.workbook-chart');
    const select = frame.querySelector('.chart-select');
    const launcher = document.querySelector('[data-structure-command="updateChart"]');
    select.focus();
    key(select, 'F2');
    assert.equal(panel.hidden, false);
    assert.equal(launcher.getAttribute('aria-expanded'), 'true');
    assert.equal(launcher.disabled, true);
    assert.ok(panel.matches('aside'));
    assertSameNode(panel.parentElement, element('grid').parentElement);
    assert.equal(element('structure-dialog').open, false);
    assertSameNode(document.activeElement, element('chart-title'));
    assert.equal(element('chart-title').value, '');
    assert.equal(element('chart-legend').checked, true);
    assert.equal(element('chart-series-0-color').value, '#cc8811');
    assert.equal(element('chart-series-0-color').getAttribute('aria-haspopup'), 'dialog');
    assertNoNode(element('chart-category-color'));
    assert.equal(element('chart-series-1-color').value, frame.querySelectorAll('svg rect')[1].getAttribute('fill'));
    assert.equal(element('chart-category-sheet').value, 'Stations');
    assert.equal(element('chart-category-range').value, 'A7:A8');
    assert.equal(element('chart-series-1-range').value, 'C7:C8');
    assert.equal(apply.disabled, true);
    element('chart-legend').click();
    assert.equal(apply.disabled, false);
    change('chart-title', 'Stations');
    change('chart-category-sheet', sheet);
    change('chart-series-1-range', 'E7:F8');
    apply.click();
    assert.match(element('inspector-message').textContent, /one row or column/);
    assert.equal(posts.length, 0);
    change('chart-series-1-range', '$e$7:$e$8');
    change('chart-series-1-color', '#3a70db');
    apply.click();
    await setImmediate();
    assert.deepEqual(posts, [{ version: 'v1', edit: { kind: 'updateChart', sheet, range: '', chart: {
        id: chart.id, title: 'Stations', legend: false, categorySource: { sheet, range: 'A7:A8' },
        series: [{ index: 1, color: '#3A70DB', source: { sheet: 'Stations', range: 'E7:E8' } }],
    } } }]);
    assert.equal(panel.hidden, true);
    assert.equal(launcher.getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, document.querySelector('.chart-select'));
    assert.equal(element('address').value, 'A1');
});

test('Chart tools clear one of two identical titles and preserve unsupported sources', async t => {
    const second = { ...chart, title: 'Totals', categorySource: null, series: [{ name: 'Total', values: [5, 6] }] };
    const { document, element, change, posts, apply } = await openWorkbook(t,
        [{ ...chart, title: 'Totals', id: 'first' }, second]);
    document.querySelectorAll('.chart-select')[1].click();
    assert.equal(element('editor-tab-chart').hidden, false);
    element('editor-tab-chart').click();
    document.querySelector('[data-structure-command="updateChart"]').click();
    assert.equal(element('chart-title').value, 'Totals');
    assert.ok(element('chart-category-range').closest('[hidden]'));
    assert.ok(element('chart-series-0-range').closest('[hidden]'));
    change('chart-title', '');
    apply.click();
    await setImmediate();
    assert.deepEqual(posts[0].edit, { kind: 'updateChart', sheet, range: '', chart: { id: chart.id, title: '' } });
});

test('chart controls cancel edits and target untitled charts by ID when moving and deleting', async t => {
    const { document, element, change, key, posts, panel } = await openWorkbook(t);
    const select = document.querySelector('.chart-select');
    select.click();
    document.querySelector('.chart-edit').click();
    change('chart-title', 'Unsaved');
    key(element('chart-title'), 'Escape');
    assert.equal(panel.hidden, true);
    assertSameNode(document.activeElement, select);
    assert.equal(posts.length, 0);
    key(select, 'ContextMenu');
    const edit = [...document.querySelectorAll('[role="menuitem"]')].find(item => item.textContent === 'Edit chart');
    edit.click();
    assert.equal(element('chart-title').value, '');
    element('inspector-cancel').click();
    document.querySelector('.chart-move').click();
    assert.equal(element('structure-dialog').open, true);
    change('structure-chart-range', 'D5:H16');
    element('structure-apply').click();
    await setImmediate();
    assert.deepEqual(posts[0].edit, { kind: 'positionChart', sheet, range: 'D5:H16', chart: { id: chart.id } });
    document.querySelector('.chart-delete').click();
    await setImmediate();
    assert.deepEqual(posts[1].edit, { kind: 'deleteChart', sheet, range: 'A1', chart: { id: chart.id } });
});

test('missing or ambiguous chart IDs cannot open the edit panel', async t => {
    const { document, element, key, panel, posts } = await openWorkbook(t, [
        { ...chart, title: 'Legacy', id: undefined }, chart, chart,
    ]);
    for (const select of document.querySelectorAll('.chart-select')) {
        select.click();
        key(select, 'F2');
        assert.equal(panel.hidden, true);
        assert.equal(document.querySelector('[data-structure-command="updateChart"]').disabled, true);
    }
    assert.equal(element('chart-tools-button').disabled, true);
    assertNoNode(document.querySelector('.chart-edit'));
    assert.equal(posts.length, 0);
});

test('horizontal bars are available for insertion and render signed values in workbook previews', async t => {
    const { window, document, element, change, key, posts } = await openWorkbook(t, []);
    change('address', 'A1:C3');
    key(element('address'), 'Enter');
    element('editor-tab-insert').click();
    element('chart-tools-button').click();
    change('structure-chart-type', 'bar');
    element('structure-apply').click();
    await setImmediate();
    assert.deepEqual(posts[0].edit, { kind: 'addChart', type: 'bar', sheet, range: 'A1:C3' });

    const bar = { ...chart, series: [{ ...chart.series[0], values: [-10, 20] }] };
    window.fetch = async () => Response.json({ version: 'v2', sheets: [{ name: sheet, cells: [], charts: [bar] }] });
    const result = await new window.WorkbookClient(documentId).preview('v2', [], 'token');
    const graphic = window.CellBridgeWorkbookCharts.render(result.sheets[0].charts,
        [0, 50, 100, 150, 200, 250, 450], Array.from({ length: 15 }, (_, i) => i * 20), 100);
    const [negative, positive] = graphic.querySelectorAll('svg rect');
    const number = (node, attr) => Number(node.getAttribute(attr));
    assert.equal(number(negative, 'x') + number(negative, 'width'), number(positive, 'x'));
    assert.ok(number(negative, 'y') < number(positive, 'y'));
    assert.equal(number(negative, 'height'), number(positive, 'height'));
    assert.ok(Math.abs(number(positive, 'width') / number(negative, 'width') - 2) < 1e-8);
});
