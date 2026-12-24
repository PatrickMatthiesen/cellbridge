import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'workbook-client.js', 'workbook-summary.js', 'editor-session.js', 'workbook.js',
].map(name => readFile(new URL(name, assets), 'utf8')));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const cell = (address, value, options = {}) => ({
    address, value, formula: null, rawType: 'string', readOnly: false, calculated: false, ...options,
});
const range = (startRow, startColumn, endRow = startRow, endColumn = startColumn) =>
    ({ startRow, startColumn, endRow, endColumn });
const sheet = (name, cells, options = {}) => ({
    name, cells, readOnly: false, readOnlyRanges: [], date1904: false, ...options,
    layout: { defaultRowHeight: 21, defaultColumnWidth: 18, ...options.layout },
});

test('Ctrl navigation follows data blocks and includes pending cells in the last used position', async t => {
    const workbook = await openWorkbook(t, [sheet('Data', [
        cell('A1', 'one'), cell('A2', 'two'), cell('A3', 'three'), cell('A6', 'six'),
        cell('C6', '0'), cell('E9', 'last')
    ])]);
    const { grid, key, selection, select, element } = workbook;
    key('ArrowDown', { ctrlKey: true });
    assert.equal(selection(), 'A3');
    key('ArrowDown', { ctrlKey: true, shiftKey: true });
    assert.equal(selection(), 'A3:A6');
    select('A6');
    key('ArrowRight', { ctrlKey: true });
    assert.equal(selection(), 'C6');
    key('End', { ctrlKey: true });
    assert.equal(selection(), 'E9');
    select('H12');
    grid.focus();
    key('x');
    key('Enter', {}, element('cell-editor'));
    key('Home', { ctrlKey: true });
    assert.equal(selection(), 'A1');
    key('End', { ctrlKey: true });
    assert.equal(selection(), 'H12');
    key('Delete');
    key('End', { ctrlKey: true });
    assert.equal(selection(), 'E9');
});

test('Ctrl+D and Ctrl+R use the existing fill commands when a range can be filled', async t => {
    const workbook = await openWorkbook(t, [sheet('Data', [cell('A1', 'source')])]);
    const { element, key, select } = workbook;
    assert.equal(key('d', { ctrlKey: true }), true);
    select('A1:A3');
    assert.equal(key('d', { ctrlKey: true }), false);
    assert.equal(element('cell-A3').textContent, 'source');
    select('A3:C3');
    assert.equal(key('r', { ctrlKey: true }), false);
    assert.equal(element('cell-C3').textContent, 'source');
    key('z', { ctrlKey: true });
    assert.equal(element('cell-C3').textContent, '');
    assert.equal(element('cell-A3').textContent, 'source');
});

async function openWorkbook(t, sheets, options = {}) {
    t.mock.timers.enable({ apis: ['setTimeout', 'setInterval'] });
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', '/api/workbooks/' + id), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
    const element = id => window.document.getElementById(id);
    const grid = element('grid');
    const handle = element('fill-handle');
    const preview = element('fill-preview');
    const selection = element('selection');
    const name = element('address');
    const origin = { x: 43, y: 81 };
    window.document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, {
        clientWidth: { value: 740 }, clientHeight: { value: 300 },
        clientLeft: { value: 2 }, clientTop: { value: 1 },
    });
    grid.getBoundingClientRect = () => ({ left: origin.x - grid.clientLeft, top: origin.y - grid.clientTop });
    grid.scrollTo = (left, top) => { grid.scrollLeft = left; grid.scrollTop = top; };
    let captured;
    grid.setPointerCapture = pointerId => { captured = pointerId; };
    grid.hasPointerCapture = pointerId => captured === pointerId;
    grid.releasePointerCapture = () => { captured = undefined; };
    const frames = new Map();
    let frameId = 0;
    window.requestAnimationFrame = callback => {
        frames.set(++frameId, callback);
        return frameId;
    };
    window.cancelAnimationFrame = id => frames.delete(id);
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} };
    Object.assign(window, { setTimeout, clearTimeout, setInterval, clearInterval });
    const requests = [];
    const workbook = {
        name: 'Test workbook', version: 'v1', csrfToken: 'token', canWrite: true, canEdit: true,
        mergeScope: 'generation-and-sheets', sheets, ...options,
    };
    window.fetch = async (url, { method, body }) => {
        if (url.endsWith('/presence')) return Response.json({ version: 'v1', canWrite: true, collaborators: [] });
        requests.push({ method, body: body && JSON.parse(body) });
        return Response.json(method === 'POST' ? { ...workbook, version: 'v2' } : workbook);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(grid.hidden, false, element('notice-text').textContent);

    function point(row, column, zoom = 100) {
        const height = Math.round(28 * zoom / 100);
        const width = Math.round(126 * zoom / 100);
        return {
            clientX: origin.x + 46 + width * (column - 0.5) - grid.scrollLeft,
            clientY: origin.y + height * (row + 0.5) - grid.scrollTop,
        };
    }

    function pointer(type, options = {}, target = grid) {
        const event = new window.PointerEvent(type, {
            bubbles: true, cancelable: true, isPrimary: true, pointerId: 7, pointerType: 'mouse',
            buttons: type === 'pointerdown' || type === 'pointermove' ? 1 : 0, ...options,
        });
        target.dispatchEvent(event);
        return event;
    }

    function press(options = {}) {
        const { top, left, height, width } = selection.style;
        return pointer('pointerdown', {
            clientX: origin.x + parseFloat(left) + parseFloat(width) - grid.scrollLeft - 4,
            clientY: origin.y + parseFloat(top) + parseFloat(height) - grid.scrollTop - 4,
            ...options,
        }, handle);
    }

    function key(key, options = {}, target = grid) {
        return target.dispatchEvent(new window.KeyboardEvent('keydown', {
            key, bubbles: true, cancelable: true, ...options,
        }));
    }

    return {
        grid, element, handle, preview, pointer, press, key, point, requests,
        capture: () => captured,
        notice: () => element('notice-text').textContent,
        status: () => element('save-status').textContent,
        selection: () => name.value,
        select(address) {
            name.focus();
            name.value = address;
            key('Enter', {}, name);
        },
        dragTo(row, column, zoom) {
            assert.equal(press().defaultPrevented, true);
            pointer('pointermove', point(row, column, zoom));
            pointer('pointerup', point(row, column, zoom));
        },
        async save() {
            key('s', { ctrlKey: true }, window.document);
            await setImmediate();
            return requests.find(request => request.method === 'POST')?.body.changes;
        },
        runFrame() {
            const callbacks = [...frames.values()];
            frames.clear();
            for (const callback of callbacks) callback();
        },
    };
}

test('drag fill repeats rows, shifts relative formula references and records one undo', async t => {
    const cells = [
        cell('B2', '1', { formula: '=A1+$A2+B$1+$C$1' }), cell('C2', 'north'),
        cell('B3', '2', { formula: '=A2+$A3+B$1+$C$1' }), cell('C3', 'south'),
        cell('C4', 'old'),
    ];
    const editor = await openWorkbook(t, [sheet('Data', cells)]);
    editor.select('C3:B2');
    editor.press();
    assert.equal(editor.capture(), 7);
    editor.pointer('pointermove', editor.point(7, 3));
    assert.equal(editor.preview.hidden, false);
    assert.equal(editor.preview.style.top, '112px');
    assert.equal(editor.preview.style.height, '112px');
    assert.equal(editor.preview.style.width, '252px');
    assert.equal(editor.selection(), 'B2:C3');
    assert.equal(editor.element('cell-C4').textContent, 'old');
    editor.pointer('pointerup', editor.point(7, 3));
    assert.equal(editor.capture(), undefined);
    assert.equal(editor.preview.hidden, true);
    assert.equal(editor.selection(), 'B2:C7');
    assert.equal(editor.grid.getAttribute('aria-activedescendant'), 'cell-C3');
    assert.equal(editor.element('cell-C4').textContent, 'north');
    assert.equal(editor.element('cell-C5').textContent, 'south');
    assert.equal(editor.element('cell-C6').textContent, 'north');
    editor.key('z', { ctrlKey: true });
    assert.equal(editor.element('cell-C4').textContent, 'old');
    assert.equal(editor.element('cell-C5').textContent, '');
    assert.equal(editor.status(), 'Saved');
    editor.key('z', { ctrlKey: true, shiftKey: true });
    const expected = [];
    for (let row = 4; row <= 7; row++) expected.push(
        { sheet: 'Data', address: 'B' + row, value: `=A${row - 1}+$A${row}+B$1+$C$1`, formula: true },
        { sheet: 'Data', address: 'C' + row, value: row % 2 ? 'south' : 'north' },
    );
    assert.deepEqual(await editor.save(), expected);
});

test('drag fill hit testing stays on a pinned column after scrolling in both directions', async t => {
    const editor = await openWorkbook(t, [sheet('Data', [cell('A1', 'source')], {
        layout: { frozenRows: 1, frozenColumns: 1 },
    })]);
    const point = editor.point(3, 1);
    editor.grid.scrollLeft = 1260;
    editor.grid.scrollTop = 56;
    editor.select('A1');
    editor.press();
    editor.pointer('pointermove', point);
    assert.equal(editor.preview.style.left, '1306px');
    editor.pointer('pointerup', point);
    assert.equal(editor.selection(), 'A1:A5');
    assert.equal(editor.element('cell-A5').textContent, 'source');
});

test('a tap and a drag back into the source leave the worksheet untouched', async t => {
    const editor = await openWorkbook(t, [sheet('Data', [cell('A1', 'source')])]);
    const { clientX, clientY } = editor.press();
    editor.pointer('pointerup', { clientX, clientY });
    assert.equal(editor.selection(), 'A1');
    editor.press();
    editor.pointer('pointermove', editor.point(3, 1));
    assert.equal(editor.preview.hidden, false);
    editor.pointer('pointermove', editor.point(1, 1));
    assert.equal(editor.preview.hidden, true);
    editor.pointer('pointerup', editor.point(1, 1));
    assert.equal(editor.selection(), 'A1');
    assert.equal(editor.status(), 'Saved');
});

test('leftward and upward fills repeat the full rectangular source in reverse direction', async t => {
    const editor = await openWorkbook(t, [sheet('Data', [
        cell('C4', 'a'), cell('D4', '1', { formula: '=D4+$B4+C$1' }),
        cell('C5', 'b'), cell('D5', 'c'), cell('C3', 'keep'),
    ])]);
    editor.select('C4:D5');
    editor.dragTo(4, 1);
    assert.equal(editor.selection(), 'A4:D5');
    editor.select('C4:D5');
    editor.dragTo(2, 4);
    assert.equal(editor.selection(), 'C2:D5');
    assert.deepEqual(await editor.save(), [
        { sheet: 'Data', address: 'A4', value: 'a' },
        { sheet: 'Data', address: 'B4', value: '=B4+$B4+A$1', formula: true },
        { sheet: 'Data', address: 'A5', value: 'b' },
        { sheet: 'Data', address: 'B5', value: 'c' },
        { sheet: 'Data', address: 'C2', value: 'a' },
        { sheet: 'Data', address: 'D2', value: '=D2+$B2+C$1', formula: true },
        { sheet: 'Data', address: 'C3', value: 'b' },
        { sheet: 'Data', address: 'D3', value: 'c' },
    ]);
});

test('Escape, lost pointer, pointer cancellation, blur and sheet change discard the preview', async t => {
    const editor = await openWorkbook(t, [sheet('Data', [cell('A1', 'source')]), sheet('Other', [])]);
    for (const cancel of [
        () => assert.equal(editor.key('Escape'), false),
        () => editor.pointer('lostpointercapture'),
        () => editor.pointer('pointercancel'),
        () => editor.grid.blur(),
        () => editor.element('sheets').lastElementChild.click(),
    ]) {
        editor.select('A1:B1');
        editor.press();
        editor.pointer('pointermove', editor.point(3, 2));
        assert.equal(editor.preview.hidden, false);
        cancel();
        assert.equal(editor.preview.hidden, true);
        assert.equal(editor.capture(), undefined);
        editor.pointer('pointerup', editor.point(3, 2));
        assert.equal(editor.status(), 'Saved');
        assert.equal(editor.element('undo').disabled, true);
    }
    assert.equal(editor.grid.getAttribute('aria-label'), 'Worksheet Other');
    editor.element('sheets').firstElementChild.click();
    assert.equal(editor.element('cell-A3').textContent, '');
    assert.deepEqual(editor.requests.map(request => request.method), ['GET']);
});

test('fill stops at locked, merged, hidden and linked cells without a partial edit', async t => {
    const editor = await openWorkbook(t, [
        sheet('Data', [cell('A1', 'source'), cell('A2', 'old')], {
            readOnlyRanges: [range(3, 1)],
            layout: {
                merges: [range(4, 2, 4, 3)],
                rowHeights: { 5: 0 },
                columnWidths: { 5: 0 },
                internalLinks: [{ address: 'B2', targetSheet: 'Other', targetAddress: 'A1' }],
            },
        }), sheet('Other', []),
    ]);
    function reject(source, point, message) {
        editor.select(source);
        editor.press();
        editor.pointer('pointermove', point);
        assert.equal(editor.preview.hasAttribute('data-blocked'), true);
        editor.pointer('pointerup', point);
        assert.match(editor.notice(), message);
        assert.equal(editor.selection(), source);
        assert.equal(editor.status(), 'Saved');
    }
    reject('A1', editor.point(3, 1), /read-only cell A3/);
    reject('B3', editor.point(4, 2), /merged cells/);
    reject('D4', editor.point(5, 4), /hidden rows or columns/);
    const acrossHidden = editor.point(1, 5);
    reject('D1', acrossHidden, /hidden rows or columns/);
    reject('B1', editor.point(2, 2), /read-only cell B2/);
    const link = editor.element('cell-B2');
    assert.equal(editor.pointer('click', { detail: 1, pointerType: 'touch' }, link).defaultPrevented, true);
    assert.equal(editor.grid.getAttribute('aria-label'), 'Worksheet Data');
    const chartAction = editor.grid.ownerDocument.createElement('button');
    editor.element('workbook-charts').append(chartAction);
    let chartActivations = 0;
    chartAction.addEventListener('click', () => chartActivations++);
    editor.pointer('click', { detail: 1 }, chartAction);
    assert.equal(chartActivations, 0);
    editor.pointer('pointerdown', {}, chartAction);
    editor.pointer('click', { detail: 1 }, chartAction);
    assert.equal(chartActivations, 1);
    assert.equal(editor.element('cell-A2').textContent, 'old');
    assert.equal(editor.element('undo').disabled, true);
});

test('fill refuses destinations over the cell count or save byte limit', async t => {
    const editor = await openWorkbook(t, [sheet('Data', [cell('A1', 'x'.repeat(30_000))])]);
    editor.press();
    editor.grid.scrollTop = 28 * 995;
    editor.grid.dispatchEvent(new editor.grid.ownerDocument.defaultView.Event('scroll'));
    editor.pointer('pointermove', editor.point(1002, 1));
    assert.equal(editor.preview.hasAttribute('data-blocked'), true);
    editor.pointer('pointerup', editor.point(1002, 1));
    assert.match(editor.notice(), /1,000 cell changes/);
    assert.equal(editor.status(), 'Saved');
    editor.grid.scrollTop = 0;
    editor.select('A1');
    editor.dragTo(10, 1);
    assert.match(editor.notice(), /256 KiB/);
    assert.equal(editor.element('cell-A2').textContent, '');
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(await editor.save(), undefined);
});

test('fill obeys validation atomically', async t => {
    const data = sheet('Inputs', ['3', '1', '2'].map((value, index) => cell('A' + (index + 1), value, { rawType: 'number' })), {
        layout: {
            validations: [
                { ranges: [range(1, 1, 2, 1)], minimum: 0, maximum: 3, allowBlank: false },
                { ranges: [range(3, 1)], minimum: 0, maximum: 2, allowBlank: false },
            ],
        },
    });
    const editor = await openWorkbook(t, [data]);
    editor.dragTo(3, 1);
    assert.match(editor.notice(), /A3: Enter a whole number between 0 and 2/);
    assert.equal(editor.element('cell-A2').textContent, '1');
    assert.equal(editor.status(), 'Saved');
});

test('drag fill preserves numeric text and rejects an unsafe number atomically', async t => {
    const editor = await openWorkbook(t, [sheet('Data', [
        cell('A1', '1E5'), cell('B1', '1E308', { rawType: 'number' }),
        cell('A2', 'old'), cell('B2', 'keep'),
    ])]);
    editor.select('A1:B1');
    editor.dragTo(2, 2);
    assert.match(editor.notice(), /supported numeric limits/);
    assert.equal(editor.element('cell-A2').textContent, 'old');
    assert.equal(editor.element('cell-B2').textContent, 'keep');
    assert.equal(editor.selection(), 'A1:B1');
    assert.equal(editor.preview.hidden, true);
    assert.equal(editor.capture(), undefined);
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.element('undo').disabled, true);

    editor.select('A1');
    editor.dragTo(2, 1);
    assert.deepEqual(await editor.save(), [{ sheet: 'Data', address: 'A2', value: '1E5', literalType: 'string' }]);
});

test('drag fill preserves exact stored numbers and empty text', async t => {
    const raw = '0.33333333333333331';
    const editor = await openWorkbook(t, [sheet('Data', [
        cell('A1', raw, { rawType: 'number' }), cell('B1', '', { rawType: 'string' }),
        cell('A2', '0.3333333333333333', { rawType: 'number' }),
    ])]);
    editor.select('A1:B1');
    editor.dragTo(2, 2);
    assert.deepEqual(await editor.save(), [
        { sheet: 'Data', address: 'A2', value: raw, literalType: 'number' },
        { sheet: 'Data', address: 'B2', value: '', literalType: 'string' },
    ]);
});

test('fill is unavailable in view-only workbooks', async t => {
    const editor = await openWorkbook(t, [sheet('Data', [cell('A1', 'source')])], { canEdit: false, canWrite: false });
    assert.equal(editor.handle.hidden, true);
    editor.dragTo(2, 1);
    assert.equal(editor.status(), 'View only');
    assert.equal(await editor.save(), undefined);
});

test('zoom, scrolling and edge scrolling track the destination by worksheet coordinates', async t => {
    const editor = await openWorkbook(t, [sheet('Data', [cell('C4', 'source')])]);
    editor.element('zoom-in').click();
    editor.element('zoom-in').click();
    editor.select('C4');
    editor.grid.scrollLeft = 100;
    editor.grid.scrollTop = 70;
    editor.press();
    editor.pointer('pointermove', editor.point(5, 3, 120));
    assert.equal(editor.preview.style.top, '170px');
    assert.equal(editor.preview.style.height, '34px');
    const edge = { ...editor.point(11, 3, 120), clientY: 379 };
    editor.pointer('pointermove', edge);
    const initialHeight = parseFloat(editor.preview.style.height);
    editor.runFrame();
    editor.runFrame();
    assert.ok(editor.grid.scrollTop > 70);
    assert.ok(parseFloat(editor.preview.style.height) > initialHeight);
    editor.pointer('pointerup', edge);
    const changes = await editor.save();
    assert.equal(changes[0].address, 'C5');
    assert.ok(changes.length > 6);
    assert.ok(changes.every(change => change.address.startsWith('C') && change.value === 'source'));
});
