import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'workbook-client.js', 'workbook-summary.js', 'workbook-charts.js', 'editor-session.js', 'workbook.js',
].map(name => readFile(new URL(name, assets), 'utf8')));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const sheetName = 'Sales figures';
const tableRange = { startRow: 2, startColumn: 2, endRow: 4, endColumn: 3 };
const cells = value => [{ address: 'A1', value, formula: null, rawType: 'string', readOnly: false }];
const view = (revision = 1, value = 'Original') => ({
    name: 'Planning', canWrite: true, canEdit: true, version: 'v' + revision,
    csrfToken: 'token-' + revision, mergeScope: 'same-sheet',
    sheets: [{ name: sheetName, readOnly: false, cells: cells(value), readOnlyRanges: [], layout: {
        tables: [{ range: tableRange, name: 'Sales', header: true, style: null, showRowStripes: true }],
        tableInputs: [{ ...tableRange, startRow: 3 }],
    } }, { name: 'Another sheet', readOnly: false, cells: [], readOnlyRanges: [] }],
});

async function openWorkbook(t, initial, ...responses) {
    const url = '/api/workbooks/' + id;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
    const { document, Event, KeyboardEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    grid.style.cssText = '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} };
    const dialog = element('structure-dialog');
    // jsdom does not implement modal dialogs.
    dialog.showModal = () => dialog.setAttribute('open', '');
    dialog.close = () => {
        dialog.removeAttribute('open');
        dialog.dispatchEvent(new Event('close'));
    };
    const requests = [];
    window.fetch = async (target, { method, headers, body }) => {
        assert.equal(new URL(target, window.location.href).pathname, url);
        requests.push({ method, token: headers.get('X-CellBridge-CSRF'), body: body && JSON.parse(body) });
        if (requests.length === 1) return Response.json(initial);
        const reply = responses[requests.length - 2];
        assert.ok(reply, 'Unexpected workbook request');
        return typeof reply === 'function' ? reply() : Response.json(reply);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.ok(element('address').value, element('notice-text').textContent);
    const change = (field, value) => {
        field.value = value;
        field.dispatchEvent(new Event('change', { bubbles: true }));
    };
    return {
        element, document, dialog, requests, change,
        key(key, modifiers = {}) {
            grid.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers }));
        },
        select(range) {
            const name = element('address');
            name.focus();
            name.value = range;
            name.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
        },
        open(kind) {
            element('structure').click();
            assert.equal(dialog.open, true);
            change(element('structure-command'), kind);
        },
        input(name, value) {
            const field = dialog.querySelector(`fieldset:not([hidden]) [name="${name}"]:enabled`);
            assert.ok(field, name);
            change(field, value);
        },
        edit(value) {
            const input = element('value');
            input.focus();
            input.value = value;
            input.dispatchEvent(new Event('input'));
        },
        submit() { element('structure-form').requestSubmit(element('structure-apply')); },
    };
}

for (const [command, dimensions, nextCell] of [
    ['rowHeight', 'rowHeights', 'A2'],
    ['columnWidth', 'columnWidths', 'B1'],
]) {
    test(`Delete and Save after hiding with ${command} clear only the visible cell`, async t => {
        const initial = view();
        initial.sheets[0].cells.push({ ...cells('Visible')[0], address: nextCell });
        const hidden = view(2);
        hidden.sheets[0].layout[dimensions] = { 1: 0 };
        hidden.sheets[0].cells = initial.sheets[0].cells;
        const saved = view(3);
        saved.sheets[0].layout[dimensions] = { 1: 0 };
        const workbook = await openWorkbook(t, initial, hidden, saved);
        workbook.open(command);
        workbook.input('size', '0');
        workbook.submit();
        await setImmediate();
        const grid = workbook.element('grid');
        assert.equal(workbook.document.activeElement, grid);
        assert.equal(workbook.element('cell-A1'), null);
        const selected = workbook.element('address').value;
        const descendant = grid.getAttribute('aria-activedescendant');

        workbook.key('Delete');
        workbook.key('s', { ctrlKey: true });
        await setImmediate();
        assert.deepEqual(workbook.requests[2]?.body.changes, [{ sheet: sheetName, address: nextCell, value: '' }]);
        assert.equal(selected, nextCell);
        assert.equal(descendant, 'cell-' + nextCell);
        assert.equal(workbook.element('cell-' + nextCell).textContent, '');
    });

    test(`initial load skips a hidden cell and its ${command} can still be restored`, async t => {
        const hidden = view();
        hidden.sheets[0].layout[dimensions] = { 1: 0 };
        const workbook = await openWorkbook(t, hidden, view(2));
        assert.equal(workbook.element('address').value, nextCell);
        workbook.select('A1');
        assert.equal(workbook.element('value').readOnly, true);
        workbook.key('Delete');
        workbook.key('s', { ctrlKey: true });
        await setImmediate();
        assert.equal(workbook.requests.length, 1);
        workbook.open(command);
        workbook.input('size', '15');
        workbook.submit();
        await setImmediate();
        assert.deepEqual(workbook.requests[1].body.edit, { kind: command, sheet: sheetName, range: 'A1', size: 15 });
        assert.equal(workbook.element('cell-A1').textContent, 'Original');
        assert.equal(workbook.element('value').readOnly, false);
    });
}

test('a worksheet with no visible cells blocks editing and keeps Go To available for unhiding', async t => {
    const hidden = view();
    hidden.sheets[0].layout.defaultRowHeight = 0;
    const workbook = await openWorkbook(t, hidden);
    const grid = workbook.element('grid');
    assert.equal(grid.hasAttribute('aria-activedescendant'), false);
    assert.equal(workbook.element('value').readOnly, true);
    assert.equal(workbook.element('bold').disabled, true);
    assert.equal(workbook.element('address').disabled, false);
    workbook.key('F2');
    assert.equal(workbook.element('cell-editor').hidden, true);
    workbook.key('Delete');
    workbook.key('s', { ctrlKey: true });
    await setImmediate();
    assert.equal(workbook.requests.length, 1);
});

test('keyboard navigation selects a visible merged cell with a hidden anchor row', async t => {
    const hidden = view();
    hidden.sheets[0].layout.rowHeights = { 1: 0 };
    hidden.sheets[0].layout.merges = [{ startRow: 1, startColumn: 1, endRow: 2, endColumn: 1 }];
    const workbook = await openWorkbook(t, hidden);
    assert.equal(workbook.element('grid').getAttribute('aria-activedescendant'), 'cell-A1');
    assert.equal(workbook.element('value').readOnly, false);
    workbook.key('ArrowRight');
    assert.equal(workbook.element('address').value, 'B2');
    workbook.key('ArrowLeft');
    assert.equal(workbook.element('address').value, 'A1');
    workbook.key('ArrowDown');
    assert.equal(workbook.element('address').value, 'A3');
});

for (const [command, options, expected, selection = 'B2:C4'] of [
    ['insertRow', {}, {}],
    ['deleteRow', {}, {}],
    ['insertColumn', {}, {}],
    ['deleteColumn', {}, {}],
    ['rowHeight', { size: '23.5' }, { size: 23.5 }],
    ['columnWidth', { size: '18.75' }, { size: 18.75 }],
    ['merge', {}, {}],
    ['split', {}, {}, 'C2'],
    ['border', { color: '#104a6b' }, { color: '#104A6B' }],
    ['createTable', {}, { header: true }],
    ['createTable', { name: ' Sales2026 ' }, { name: 'Sales2026', header: true }],
    ['resizeTable', { range: '$B$2:$D$6' }, { range: 'B2:D6' }, 'C3'],
    ['styleTable', { type: 'TableStyleMedium9' }, { type: 'TableStyleMedium9' }],
    ['renameTableHeader', { name: 'Net price' }, { name: 'Net price' }, 'B2'],
    ['toggleTableTotals', {}, {}, 'C3'],
    ['setTableColumnFormula', { name: '=[@Price]*[@Quantity]' }, { name: '=[@Price]*[@Quantity]' }, 'C3'],
    ['deleteTable', {}, {}],
    ['addChart', { type: 'line', name: ' Trend ' }, { type: 'line', name: 'Trend' }],
    ['addChart', { type: 'column' }, { type: 'column' }],
    ['addChart', { type: 'pie' }, { type: 'pie' }],
    ['deleteChart', { name: ' Trend ' }, { name: 'Trend' }],
    ['addRule', { operator: 'lessThan', value: '-2.5', color: '#eccf65' },
        { type: 'comparison', operator: 'lessThan', value: -2.5, color: '#ECCF65' }],
    ['addRule', { type: 'colorScale' }, { type: 'colorScale' }],
    ['addRule', { type: 'dataBar' }, { type: 'dataBar' }],
    ['clearRules', {}, {}],
]) {
    test(`posts ${command}${options.type ? ' ' + options.type : ''} from the current worksheet and range`, async t => {
        const workbook = await openWorkbook(t, view(), view(2, 'Refreshed'));
        workbook.select(selection);
        workbook.open(command);
        for (const [name, value] of Object.entries(options)) workbook.input(name, value);
        workbook.submit();
        await setImmediate();
        assert.deepEqual(workbook.requests[1], { method: 'POST', token: 'token-1', body: {
            version: 'v1', edit: { kind: command, sheet: sheetName, range: selection, ...expected },
        } });
        assert.equal(workbook.requests.length, 2);
        assert.equal(workbook.dialog.open, false);
        assert.equal(workbook.element('address').value, selection);
        assert.equal(workbook.element('cell-A1').textContent, 'Refreshed');
    });
}

test('flushes the open draft before authoring and blocks duplicate or conflicting UI actions', async t => {
    const cellSave = Promise.withResolvers();
    const structuralSave = Promise.withResolvers();
    const workbook = await openWorkbook(t, view(), () => cellSave.promise, () => structuralSave.promise);
    workbook.edit('Committed first');
    workbook.open('insertRow');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(workbook.requests[1], { method: 'POST', token: 'token-1', body: {
        version: 'v1', changes: [{ sheet: sheetName, address: 'A1', value: 'Committed first' }],
    } });
    workbook.submit();
    workbook.element('sheets').lastElementChild.click();
    workbook.element('structure-cancel').click();
    const cancel = new workbook.document.defaultView.Event('cancel', { cancelable: true });
    assert.equal(workbook.dialog.dispatchEvent(cancel), false);
    assert.equal(workbook.dialog.open, true);
    assert.equal(workbook.requests.length, 2);

    cellSave.resolve(Response.json(view(2, 'Committed first')));
    await setImmediate();
    assert.deepEqual(workbook.requests[2], { method: 'POST', token: 'token-2', body: {
        version: 'v2', edit: { kind: 'insertRow', sheet: sheetName, range: 'A1' },
    } });
    structuralSave.resolve(Response.json(view(3)));
    await setImmediate();
    assert.equal(workbook.element('undo').disabled, true);
    assert.equal(workbook.document.activeElement, workbook.element('grid'));
    assert.equal(workbook.element('save-status').textContent, 'Saved');
});

test('resize uses the header-inclusive range and rejects a different upper-left cell', async t => {
    const workbook = await openWorkbook(t, view());
    workbook.select('C3');
    workbook.open('resizeTable');
    assert.equal(workbook.element('structure-table-range').value, 'B2:C4');
    workbook.input('range', 'B3:D6');
    workbook.submit();
    await setImmediate();
    assert.equal(workbook.requests.length, 1);
    assert.match(workbook.element('structure-message').textContent, /starts at B2/);
});

for (const [permission, modify] of [
    ['document write grant', workbook => { workbook.canWrite = false; }],
    ['workbook editing permission', workbook => { workbook.canEdit = false; }],
    ['worksheet editing permission', workbook => { workbook.sheets[0].readOnly = true; }],
]) {
    test(`requires ${permission}`, async t => {
        const initial = view();
        modify(initial);
        const workbook = await openWorkbook(t, initial);
        assert.equal(workbook.element('structure').disabled, true);
        workbook.element('structure').click();
        assert.equal(workbook.dialog.open, false);
        assert.equal(workbook.requests.length, 1);
    });
}

for (const [name, reply, message] of [
    ['a conflict', () => Response.json({}, { status: 409 }), /newer workbook version/],
    ['an unknown outcome', () => { throw new Error('Connection lost'); }, /may have saved/],
]) {
    test(`blocks further structural edits after ${name}`, async t => {
        const workbook = await openWorkbook(t, view(), reply);
        workbook.open('insertRow');
        workbook.submit();
        await setImmediate();
        assert.match(workbook.element('structure-message').textContent, message);
        assert.equal(workbook.element('structure-apply').disabled, true);
        assert.equal(workbook.element('save-status').textContent, 'Reload required');
        workbook.element('structure-cancel').click();
        assert.equal(workbook.element('structure').disabled, true);
        assert.equal(workbook.requests.length, 2);
    });
}

test('a reconciled cell conflict still requires reviewing the range before authoring', async t => {
    const workbook = await openWorkbook(t, view(), () => Response.json({}, { status: 409 }),
        view(2), view(3, 'Local'));
    workbook.edit('Local');
    workbook.open('insertRow');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(workbook.requests.map(request => request.method), ['GET', 'POST', 'GET', 'POST']);
    assert.equal(workbook.requests[3].body.version, 'v2');
    assert.equal(workbook.requests[3].body.changes[0].value, 'Local');
    assert.match(workbook.element('structure-message').textContent, /review the selection/);
    assert.equal(workbook.element('structure-apply').disabled, true);
});

test('a rejected cell save keeps the draft pending and never posts the structural command', async t => {
    const workbook = await openWorkbook(t, view(), () => Response.json({ error: 'The worksheet is locked.' }, { status: 423 }));
    workbook.edit('Keep this');
    workbook.open('insertRow');
    workbook.submit();
    await setImmediate();
    assert.equal(workbook.requests.length, 2);
    assert.ok(workbook.requests[1].body.changes);
    assert.match(workbook.element('structure-message').textContent, /worksheet is locked/);
    workbook.element('structure-cancel').click();
    assert.equal(workbook.element('value').value, 'Keep this');
    assert.equal(workbook.element('save').disabled, false);
});
