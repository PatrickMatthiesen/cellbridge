import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, client, workbook] = await Promise.all(['Workbook.html', 'workbook-client.js', 'workbook.js'].map(readAsset));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const a1 = { sheet: 0, row: 0, column: 0 };
const last = { sheet: 1, row: 9999, column: 127 };

async function openWorkbook(t, readOnly = false) {
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', '/api/workbooks/' + id), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true
    });
    closeAfterTest(t, window);
    const { document } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, {
        clientWidth: { value: 365 }, clientHeight: { value: 180 }, clientLeft: { value: 2 }, clientTop: { value: 1 }
    });
    grid.getBoundingClientRect = () => ({ left: 10, top: 100 });
    grid.scrollTo = (left, top) => { grid.scrollLeft = left; grid.scrollTop = top; };
    window.ResizeObserver = class { observe() {} disconnect() {} };
    window.TextEncoder = TextEncoder;
    const sheet = { readOnly, readOnlyRanges: [], cells: [
        { address: 'A5', value: 'Include', rawType: 'string', formula: null, readOnly }
    ] };
    const requests = [];
    window.fetch = async (_, { method }) => {
        requests.push(method);
        return Response.json({
            name: 'Budget', version: 'v1', presenceScope: 'scope', csrfToken: 'token', canEdit: !readOnly, canWrite: !readOnly,
            sheets: [
                { ...sheet, name: 'Plan', layout: {
                    defaultColumnWidth: 10, frozenColumns: 1, frozenRows: 1, rowHeights: { 4: 0 }, columnWidths: { 4: 0 },
                    merges: [{ startRow: 2, startColumn: 2, endRow: 2, endColumn: 3 }]
                } },
                { ...sheet, name: 'Costs', readOnly: true, layout: { rowHeights: { 2: 0 } } }
            ]
        });
    };
    let presence;
    window.CellBridgeSession = () => ({ changed() {}, collaborate(options) { presence = options.presence; } });
    window.eval(client);
    window.eval(workbook);
    await setImmediate();
    assert.ok(presence, element('notice-text').textContent);
    return {
        window, element, grid, presence, requests,
        select(range) {
            const box = element('address');
            box.value = range;
            box.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', cancelable: true }));
        }
    };
}

test('reads only normalized coordinates, including merged cells, and observes selection and zoom changes', async t => {
    const { presence, select, element } = await openWorkbook(t);
    const changes = [];
    const stop = presence.observe(() => changes.push(structuredClone(presence.read())));
    assert.deepEqual(structuredClone(presence.read()), a1);
    select('C2');
    await setImmediate();
    assert.deepEqual(changes.at(-1), { sheet: 0, row: 1, column: 1, endRow: 1, endColumn: 2 });
    select('E5:B3');
    await setImmediate();
    assert.deepEqual(changes.at(-1), { sheet: 0, row: 2, column: 1, endRow: 4, endColumn: 4 });
    assert.equal(presence.describe(presence.read()), 'Plan!B3:E5');
    changes.length = 0;
    element('zoom-in').click();
    await setImmediate();
    assert.ok(changes.length);
    assert.deepEqual(structuredClone(presence.markers(a1)[0].rect), { left: 58, top: 132, right: 135, bottom: 154 });
    stop();
    changes.length = 0;
    select('A4');
    await setImmediate();
    assert.equal(presence.read(), null);
    assert.equal(changes.length, 0);
});

test('projects grid ranges through scroll, freezes, hidden axes and virtualization', async t => {
    const { presence, grid } = await openWorkbook(t);
    grid.scrollTo(30, 12);
    const marker = location => structuredClone(presence.markers(location)[0]);
    assert.deepEqual(marker(a1).rect, { left: 58, top: 129, right: 128, bottom: 149 });
    assert.deepEqual(marker({ sheet: 0, row: 2, column: 1 }), {
        kind: 'range', rect: { left: 98, top: 157, right: 168, bottom: 177 },
        clip: { left: 128, top: 149, right: 377, bottom: 281 }
    });
    assert.deepEqual(marker({ ...a1, endRow: 4, endColumn: 4 }).rect, { left: 58, top: 129, right: 308, bottom: 197 });
    assert.equal(marker({ ...a1, row: 3 }), undefined);
    assert.equal(marker({ ...a1, column: 3 }), undefined);
    assert.equal(marker(last), undefined);
    grid.scrollTo(2000, 90000);
    assert.equal(marker({ ...a1, row: 2, column: 1 }), undefined);
    assert.equal(presence.markers({ ...a1, endRow: 9999, endColumn: 127 }).length, 1);
    const hidden = { sheet: 0, row: 3, column: 3 };
    assert.match(presence.jump(hidden), /hidden/);
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], [2000, 90000]);
    assert.equal(presence.jump({ ...hidden, endRow: 4, endColumn: 4 }), true);
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], [140, 40]);
});

test('jumps scroll without moving local selection and can reveal a different view-only sheet', async t => {
    const { presence, select, grid, requests, element } = await openWorkbook(t, true);
    select('B3:C5');
    const before = presence.read();
    assert.equal(presence.jump({ ...last, sheet: 0 }), true);
    assert.ok(grid.scrollLeft > 0 && grid.scrollTop > 0);
    assert.ok(element('cell-DX10000'));
    assert.deepEqual(presence.read(), before);
    assert.match(presence.jump({ ...a1, sheet: 1, row: 1 }), /hidden/);
    assert.deepEqual(presence.read(), before);
    assert.equal(presence.describe(last), 'Costs!DX10000');
    assert.equal(presence.jump(last), true);
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Costs');
    assert.ok(element('cell-DX10000'));
    assert.equal(presence.markers(last).length, 1);
    assert.equal(presence.markers(a1).length, 0);
    assert.deepEqual(requests, ['GET']);
});

test('invalid locations never change the workbook or reveal out-of-bounds cells', async t => {
    const { presence } = await openWorkbook(t);
    for (const invalid of [null, {}, { ...a1, sheet: 2 }, { ...a1, sheet: '0' }, { ...a1, row: -1 },
        { ...a1, column: 0.5 }, { ...a1, row: 10000 }, { ...a1, endColumn: 4 }, { ...a1, endRow: 4 },
        { ...a1, endRow: 1, endColumn: 128 }, { ...a1, row: 2, endRow: 1, endColumn: 3 }]) {
        assert.equal(presence.describe(invalid), '');
        assert.equal(presence.markers(invalid).length, 0);
        assert.equal(typeof presence.jump(invalid), 'string');
    }
    assert.deepEqual(structuredClone(presence.read()), a1);
});

test('a private filter hides peer cursors and shifts visible markers without revealing filtered rows', async t => {
    const { presence, window, element, select } = await openWorkbook(t);
    window.CellBridgePanel = { open(dialog) { dialog.open = true; }, redirected: () => false };
    element('filter-dialog').close = function () { this.open = false; };
    select('A1:A6');
    element('filter-view').click();
    element('filter-search').value = 'Include';
    element('filter-search').dispatchEvent(new window.Event('input'));
    element('filter-apply').click();
    const filtered = { ...a1, row: 1 };
    assert.equal(presence.markers(filtered).length, 0);
    assert.match(presence.jump(filtered), /hidden/);
    assert.equal(presence.markers({ ...a1, row: 4 })[0].rect.top, 149);
    assertNoNode(element('cell-A2'));
});

test('opening the peers list and trying to jump leaves an in-progress formula untouched', async t => {
    const { presence, window, element, requests } = await openWorkbook(t);
    const input = element('value');
    input.focus();
    input.value = '=SUM(B3:';
    input.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType: 'insertText' }));
    const details = window.document.querySelector('.editor-presence');
    details.hidden = false;
    const summary = details.querySelector('summary');
    assert.equal(summary.dispatchEvent(new window.PointerEvent('pointerdown', { bubbles: true, cancelable: true })), false);
    summary.focus();
    assert.match(presence.jump(last), /Finish editing/);
    assert.match(presence.jump({ ...a1, row: 100 }), /Finish editing/);
    assert.deepEqual(structuredClone(presence.read()), a1);
    assert.equal(input.value, '=SUM(B3:');
    assert.equal(element('cell-A1').textContent, '');
    assert.deepEqual(requests, ['GET']);
});

test('switching sheets for a peer keeps unsaved local edits and never requests a save', async t => {
    const { presence, window, element, requests } = await openWorkbook(t);
    const input = element('value');
    input.focus();
    input.value = 'Local draft';
    input.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType: 'insertText' }));
    input.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', cancelable: true }));
    assert.equal(element('cell-A1').textContent, 'Local draft');
    assert.equal(presence.jump(last), true);
    assert.equal(presence.jump(a1), true);
    assert.equal(element('cell-A1').textContent, 'Local draft');
    assert.equal(element('save').disabled, false);
    assert.deepEqual(requests, ['GET']);
});
