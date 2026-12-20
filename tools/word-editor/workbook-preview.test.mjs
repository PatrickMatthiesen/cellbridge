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
const api = `/custom/workbooks/${id}/`;
const query = '?library=team%20files';
const inputs = { name: 'Inputs', readOnly: false, readOnlyRanges: [], date1904: false, cells: [] };
const requestLimit = 256 * 1024;
const escapedText = '😀é"\\\n\t'.repeat(4300);
const change = (sheet, address, value) => ({ sheet, address, value });
const saveBytes = (version, changes) => Buffer.byteLength(JSON.stringify({ version, changes }));
const formulaCell = (address, value, options = {}) => ({
    address, formula: '=Inputs!A1', rawType: 'formula', calculated: true, readOnly: false,
    value, resultType: 'number', ...options
});
const cachedCell = (address, value) => formulaCell(address, value, { formula: null, calculated: false, readOnly: true });

function chart(value, usesSavedData) {
    return {
        start: { row: 1, column: 1, x: 0, y: 0 }, end: { row: 12, column: 5, x: 0, y: 0 },
        title: 'Total', kind: 'line', labels: ['East'], usesSavedData,
        series: [{ name: 'Total', values: [value], markers: true }], minimum: 0, maximum: 100,
    };
}

function view(value = '1', version = 'v1') {
    const results = {
        ...inputs, name: 'Results', charts: [chart(Number(value), version === 'v1')],
        cells: [formulaCell('A1', value, { format: { numberFormat: 'number' } }),
            formulaCell('B1', 'cache', { formula: '=UNSUPPORTED()', calculated: false, resultType: 'text' })]
    };
    return { name: 'Workbook', version, csrfToken: 'token-' + version, canWrite: true, canEdit: true, sheets: [inputs, results] };
}

function preview(value, version = 'v1') {
    return { version, sheets: [{ name: 'Inputs', cells: [] }, {
        name: 'Results', cells: [{ address: 'A1', value, resultType: 'number' }], charts: [chart(Number(value), false)],
    }] };
}

async function open(t, initial = view()) {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', api + query), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
    const { document } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    grid.style.cssText = '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    const encoding = { instances: 0, inputs: [] };
    window.TextEncoder = class extends TextEncoder {
        constructor() {
            super();
            encoding.instances++;
        }
        encode(text) {
            encoding.inputs.push(JSON.parse(text));
            return super.encode(text);
        }
    };
    window.ResizeObserver = class { observe() {} };
    Object.assign(window, { setTimeout, clearTimeout });
    const requests = [];
    window.fetch = async (url, { method, headers, body, signal, redirect }) => {
        if (method === 'GET') return Response.json(initial);
        const { promise, resolve, reject } = Promise.withResolvers();
        const { pathname, search } = new URL(url, window.location.href);
        requests.push({ path: pathname + search, token: headers.get('X-CellBridge-CSRF'), body: JSON.parse(body),
            bytes: Buffer.byteLength(body),
            signal, redirect, respond: (data, options) => resolve(Response.json(data, options)), reject });
        return promise;
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    const value = element('value');
    const key = (target, key, ctrlKey = false) => target.dispatchEvent(new window.KeyboardEvent('keydown', {
        key, ctrlKey, bubbles: true, cancelable: true
    }));
    return {
        element, document, value, requests, encoding,
        async advance(ms = 200) {
            t.mock.timers.tick(ms);
            await setImmediate();
        },
        edit(text, draft = false) {
            value.focus();
            value.value = text;
            value.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType: 'insertText' }));
            if (!draft) value.blur();
        },
        select(address) {
            const input = element('address');
            input.focus();
            input.value = address;
            key(input, 'Enter');
        },
        cancelEdit: () => key(value, 'Escape'),
        tab(name) { [...element('sheets').children].find(tab => tab.textContent === name).click(); },
        find(text) {
            element('find').click();
            const input = element('find-text');
            input.value = text;
            input.dispatchEvent(new window.InputEvent('input', { bubbles: true }));
        },
        chartLabel: () => element('workbook-charts').querySelector('svg')?.getAttribute('aria-label'),
        cell: address => element('cell-' + address).textContent,
        undo: () => key(grid, 'z', true),
        redo: () => key(grid, 'y', true),
        save: () => key(document, 's', true),
    };
}

test('debounced previews replace cross-sheet formula results and charts without touching an active draft', async t => {
    const initial = view();
    initial.sheets[1].cells.push(cachedCell('C1', '7'));
    const editor = await open(t, initial);
    editor.edit('5');
    await editor.advance(150);
    editor.edit('12');
    editor.tab('Results');
    editor.find('12.00');
    const formula = editor.element('cell-A1');
    const formulaLabel = formula.firstElementChild;
    const cached = editor.element('cell-C1');
    const unchanged = editor.element('cell-B1');
    const row = formula.parentElement;
    assert.equal(editor.cell('A1'), '=Inputs!A1');
    assert.equal(editor.cell('B1'), '=UNSUPPORTED()');
    assert.equal(cached.textContent, '');
    assert.match(editor.chartLabel(), /Update pending/i);
    const savedPoint = editor.element('workbook-charts').querySelector('circle[r="3"]').getAttribute('cy');
    await editor.advance(199);
    assert.equal(editor.requests.length, 0);
    await editor.advance(1);

    const [request] = editor.requests;
    assert.equal(request.path, api + 'preview' + query);
    assert.equal(request.token, 'token-v1');
    assert.equal(request.redirect, 'manual');
    assert.deepEqual(request.body, { version: 'v1', changes: [{ sheet: 'Inputs', address: 'A1', value: '12' }] });
    editor.edit('draft', true);
    editor.value.setSelectionRange(1, 4);
    const address = editor.element('address').value;
    const result = preview('12');
    result.sheets[1].cells.push({ address: 'C1', value: '12', resultType: 'number' });
    request.respond(result);
    await setImmediate();

    assert.equal(editor.cell('A1'), '12.00');
    assert.equal(editor.cell('B1'), '=UNSUPPORTED()');
    assert.equal(editor.element('cell-A1'), formula);
    assert.equal(formula.firstElementChild, formulaLabel);
    assert.equal(formula.parentElement, row);
    assert.equal(editor.element('cell-B1'), unchanged);
    assert.equal(editor.element('cell-C1'), cached);
    assert.equal(cached.textContent, '12');
    assert.equal(cached.getAttribute('aria-readonly'), 'true');
    assert.equal(cached.classList.contains('numeric'), true);
    assert.equal(formula.classList.contains('match'), true);
    assert.equal(editor.element('find-result').textContent, '1 of 1');
    assert.equal(editor.element('grid').getAttribute('aria-activedescendant'), 'cell-A1');
    assert.doesNotMatch(editor.chartLabel(), /pending|saved/i);
    assert.notEqual(editor.element('workbook-charts').querySelector('circle[r="3"]').getAttribute('cy'), savedPoint);
    assert.equal(editor.value.value, 'draft');
    assert.equal(editor.document.activeElement, editor.value);
    assert.deepEqual([editor.value.selectionStart, editor.value.selectionEnd], [1, 4]);
    assert.equal(editor.element('address').value, address);
    assert.equal(editor.requests.length, 1);
    assert.equal(editor.element('save-status').textContent, 'Unsaved changes');
});

test('workbook calculation previews accept and redraw column and pie charts', async t => {
    const initial = view();
    const source = initial.sheets[1].charts[0];
    initial.sheets[1].charts = [{ ...source, kind: 'column' }, { ...source, kind: 'pie', title: 'Share' }];
    const editor = await open(t, initial);
    editor.tab('Results');
    const graphics = () => [...editor.element('workbook-charts').querySelectorAll('svg')];
    assert.match(graphics()[0].getAttribute('aria-label'), /Column chart.*saved chart data/i);
    assert.match(graphics()[1].getAttribute('aria-label'), /Pie chart.*saved chart data/i);
    const columnHeight = graphics()[0].querySelector('rect').getAttribute('height');

    editor.tab('Inputs');
    editor.edit('5');
    await editor.advance();
    const result = preview('5');
    result.sheets[1].charts = initial.sheets[1].charts.map(({ series, ...chart }) => ({
        ...chart, usesSavedData: false, series: [{ ...series[0], values: [5] }]
    }));
    editor.requests[0].respond(result);
    await setImmediate();
    editor.tab('Results');
    assert.doesNotMatch(graphics()[0].getAttribute('aria-label'), /saved|pending/i);
    assert.notEqual(graphics()[0].querySelector('rect').getAttribute('height'), columnHeight);
    assert.equal(graphics()[1].querySelector('circle title').textContent, 'East: 5');
});

test('table headers and stripes use their range and preserve explicit and conditional formats', async t => {
    const range = (startColumn, endColumn, endRow = 4) => ({ startRow: 1, startColumn, endRow, endColumn });
    const tables = [
        { range: range(1, 2, 1000000), name: 'Monthly', style: 'TableStyleMedium2', header: true, showRowStripes: true },
        { range: range(3, 3), name: 'Yearly', style: 'TableStyleMedium4', header: true, showRowStripes: true },
        { range: range(4, 4), name: 'Totals', style: 'TableStyleMedium9', header: true, showRowStripes: true },
        { range: range(5, 5), name: 'Goals', style: 'TableStyleLight1', header: true, showRowStripes: true },
        { range: range(6, 6), name: 'Other', style: 'CustomStyle', header: true, showRowStripes: true },
        { range: { ...range(3, 3, 7), startRow: 5 }, name: 'Headerless',
            style: 'TableStyleMedium4', header: false, showRowStripes: true },
        { range: { ...range(4, 4, 7), startRow: 5 }, name: 'Unbanded',
            style: 'TableStyleMedium9', header: true, showRowStripes: false }
    ];
    const cells = [
        { address: 'A1', value: 'Override', formula: null, readOnly: false,
            format: { fill: '#FFFF00', color: '#222222', bold: false, italic: true } },
        { address: 'D1', value: 'Black', formula: null, readOnly: false, format: { color: '#000000' } }
    ];
    const conditionalFormats = [{
        range: range(1, 1, 1), priority: 1, text: 'Override', fill: '#FF0000', color: '#123456', bold: true
    }];
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout: { tables, conditionalFormats } }] });
    const cell = address => editor.element('cell-' + address);
    const fill = address => cell(address).style.getPropertyValue('--cell-fill');
    assert.deepEqual(['B1', 'B2', 'B3', 'B4'].map(fill), ['#156082', '#C0E6F5', '#FFFFFF', '#C0E6F5']);
    assert.deepEqual(['C1', 'C2', 'C3', 'C5', 'C6'].map(fill), ['#196B24', '#C1F0C8', '#FFFFFF', '#C1F0C8', '#FFFFFF']);
    assert.deepEqual(['D1', 'D2', 'D3', 'D6', 'D7'].map(fill), ['#156082', '#83CCEB', '#C0E6F5', '#C0E6F5', '#C0E6F5']);
    assert.deepEqual(['E1', 'E2', 'E3'].map(fill), ['#FFFFFF', '#D9D9D9', '#FFFFFF']);
    assert.equal(fill('F1'), '');
    for (const address of ['B1', 'C1', 'D5']) assert.equal(cell(address).style.color, 'rgb(255, 255, 255)');
    for (const address of ['B1', 'C1', 'D1', 'E1']) assert.equal(cell(address).style.fontWeight, 'bold');
    assert.equal(cell('E1').style.color, '');
    assert.equal(cell('D1').style.color, '');
    assert.equal(fill('A1'), '#FFFF00');
    assert.equal(cell('A1').style.fontWeight, '');
    assert.equal(cell('A1').style.fontStyle, 'italic');
    assert.equal(cell('A1').style.color, 'rgb(34, 34, 34)');
    assert.equal(cell('A1').style.getPropertyValue('--conditional-fill'), '#FF0000');
    assert.equal(cell('A1').style.getPropertyValue('--conditional-color'), '#123456');
    editor.edit('No match');
    assert.equal(cell('A1').style.getPropertyValue('--conditional-fill'), '');
    assert.equal(fill('A1'), '#FFFF00');
    editor.select('A500');
    assert.equal(fill('A500'), '#C0E6F5');
    assert.equal(fill('A501'), '#FFFFFF');
    assert.equal(fill('C500'), '');
});

test('table previews use embedded theme colors where supplied', async t => {
    const tables = [{
        range: { startRow: 1, startColumn: 1, endRow: 3, endColumn: 1 },
        name: 'Sales', style: 'TableStyleMedium9', header: true, showRowStripes: true,
        themeColors: { header: '#FF0000', stripe: '#FF9999', body: '#FFCCCC' }
    }];
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, layout: { tables } }] });
    assert.deepEqual(['A1', 'A2', 'A3'].map(address => editor.element('cell-' + address).style.getPropertyValue('--cell-fill')),
        ['#FF0000', '#FF9999', '#FFCCCC']);
});

test('value and format edits reuse merged cells, rows, and labels through undo and redo', async t => {
    const cells = [{ address: 'A1', value: '3', formula: null, rawType: 'number', readOnly: false }];
    const layout = { merges: [{ startRow: 1, startColumn: 1, endRow: 2, endColumn: 2 }] };
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout }] });
    editor.find('needle');
    const anchor = editor.element('cell-A1');
    const label = anchor.firstElementChild;
    const row = anchor.parentElement;
    const neighbour = editor.element('cell-C1');
    const { left, width, height } = anchor.style;
    const selection = editor.element('selection').getAttribute('style');

    editor.edit('needle');
    assert.equal(label.textContent, 'needle');
    assert.equal(anchor.classList.contains('numeric'), false);
    assert.equal(anchor.classList.contains('match'), true);
    editor.element('bold').click();
    editor.element('apply-fill-color').click();
    assert.equal(anchor.style.fontWeight, 'bold');
    assert.equal(anchor.style.getPropertyValue('--cell-fill'), '#FFFF00');
    assert.equal(anchor.classList.contains('has-fill'), true);

    editor.undo();
    assert.equal(anchor.style.getPropertyValue('--cell-fill'), '');
    assert.equal(anchor.classList.contains('has-fill'), false);
    editor.undo();
    assert.equal(anchor.style.fontWeight, '');
    editor.undo();
    assert.equal(label.textContent, '3');
    assert.equal(anchor.classList.contains('numeric'), true);
    assert.equal(anchor.classList.contains('match'), false);
    editor.redo();
    assert.equal(label.textContent, 'needle');
    assert.equal(anchor.classList.contains('match'), true);

    assert.equal(editor.element('cell-A1'), anchor);
    assert.equal(anchor.firstElementChild, label);
    assert.equal(anchor.parentElement, row);
    assert.equal(editor.element('cell-C1'), neighbour);
    assert.equal(editor.element('cell-B2'), null);
    assert.deepEqual([anchor.style.left, anchor.style.width, anchor.style.height], [left, width, height]);
    assert.equal(anchor.getAttribute('aria-rowspan'), '2');
    assert.equal(anchor.getAttribute('aria-colspan'), '2');
    assert.equal(anchor.getAttribute('aria-selected'), 'true');
    assert.equal(anchor.classList.contains('active'), true);
    assert.equal(editor.element('selection').getAttribute('style'), selection);
});

test('a same-sheet edit clears completed results in place and undo restores the saved cache', async t => {
    const cells = [formulaCell('B1', '4'), cachedCell('C1', '6')];
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells }] });
    const formula = editor.element('cell-B1');
    const cached = editor.element('cell-C1');
    editor.find('18');
    editor.edit('3');
    assert.equal(formula.textContent, '=Inputs!A1');
    assert.equal(cached.textContent, '');
    await editor.advance();
    editor.requests[0].respond({ version: 'v1', sheets: [{ name: 'Inputs', cells: [
        { address: 'B1', value: '12', resultType: 'number' },
        { address: 'C1', value: '18', resultType: 'number' },
    ] }] });
    await setImmediate();
    assert.equal(formula.textContent, '12');
    assert.equal(cached.textContent, '18');
    assert.equal(cached.classList.contains('match'), true);

    editor.edit('4');
    assert.equal(formula.textContent, '=Inputs!A1');
    assert.equal(cached.textContent, '');
    assert.equal(cached.classList.contains('match'), false);
    editor.undo();
    editor.undo();
    assert.equal(editor.element('cell-B1'), formula);
    assert.equal(editor.element('cell-C1'), cached);
    assert.equal(formula.textContent, '4');
    assert.equal(cached.textContent, '6');
    assert.equal(cached.classList.contains('numeric'), true);
});

test('value changes and undo abort previews and ignore late responses', async t => {
    const editor = await open(t);
    editor.edit('5');
    await editor.advance();
    const [first] = editor.requests;
    editor.edit('12');
    assert.equal(first.signal.aborted, true);
    await editor.advance();
    const second = editor.requests[1];
    editor.tab('Results');
    second.respond(preview('12'));
    await setImmediate();
    first.respond(preview('5'));
    await setImmediate();
    assert.equal(editor.cell('A1'), '12.00');

    editor.undo();
    await editor.advance();
    const third = editor.requests[2];
    editor.undo();
    assert.equal(third.signal.aborted, true);
    editor.tab('Results');
    third.respond(preview('5'));
    await editor.advance();
    assert.equal(editor.requests.length, 3);
    assert.equal(editor.cell('A1'), '1.00');
    assert.equal(editor.cell('B1'), 'cache');
    assert.doesNotMatch(editor.chartLabel(), /pending/i);
});

test('autosave keeps a completed preview visible while waiting for the saved workbook', async t => {
    const editor = await open(t);
    editor.edit('5');
    editor.tab('Results');
    await editor.advance();
    editor.requests[0].respond(preview('5'));
    await setImmediate();
    assert.equal(editor.cell('A1'), '5.00');
    const chart = editor.element('workbook-charts').querySelector('svg');
    await editor.advance(1300);
    assert.equal(editor.requests[1].path, api + query);
    assert.equal(editor.cell('A1'), '5.00');
    assert.equal(editor.element('workbook-charts').querySelector('svg'), chart);
});

test('autosave aborts preview and queued edits use the new saved version for their next preview', async t => {
    const editor = await open(t);
    editor.edit('5');
    await editor.advance();
    const [first] = editor.requests;
    await editor.advance(1300);
    const save = editor.requests[1];
    assert.equal(first.signal.aborted, true);
    assert.equal(save.path, api + query);
    assert.equal(save.body.version, 'v1');
    editor.edit('20');
    await editor.advance();
    assert.equal(editor.requests.length, 2);

    editor.edit('draft', true);
    const saved = view('5', 'v2');
    saved.sheets[0] = { ...inputs, cells: [{ address: 'A1', value: '5', formula: null, rawType: 'number', readOnly: false }] };
    save.respond(saved);
    await setImmediate();
    assert.equal(editor.value.value, 'draft');
    first.respond(preview('5'));
    await setImmediate();
    await editor.advance();
    const next = editor.requests[2];
    assert.equal(next.path, api + 'preview' + query);
    assert.equal(next.token, 'token-v2');
    assert.deepEqual(next.body, { version: 'v2', changes: [{ sheet: 'Inputs', address: 'A1', value: '20' }] });
});

test('format changes with existing formulas leave saved results visible and skip preview', async t => {
    const editor = await open(t);
    editor.tab('Results');
    editor.element('bold').click();
    await editor.advance();
    assert.equal(editor.requests.length, 0);
    assert.equal(editor.cell('A1'), '1.00');
    assert.doesNotMatch(editor.chartLabel(), /pending/i);
});

test('a new formula in a plain workbook starts preview', async t => {
    const editor = await open(t, { ...view(), sheets: [inputs] });
    editor.edit('5');
    await editor.advance();
    assert.equal(editor.requests.length, 0);
    editor.edit('=2+2');
    await editor.advance();
    assert.equal(editor.requests[0].body.changes[0].formula, true);
    editor.requests[0].respond({ version: 'v1', sheets: [{ name: 'Inputs', cells: [{ address: 'A1', value: '4', resultType: 'number' }] }] });
    await setImmediate();
    assert.equal(editor.cell('A1'), '4');
    assert.equal(editor.value.value, '=2+2');
});

test('a chart alone triggers preview and network failure leaves stale charts visible', async t => {
    const initial = view();
    initial.sheets[1].cells = [];
    const editor = await open(t, initial);
    editor.edit('5');
    editor.tab('Results');
    assert.match(editor.chartLabel(), /Update pending/i);
    await editor.advance();
    editor.requests[0].reject(new Error('Network failed'));
    await setImmediate();
    assert.match(editor.chartLabel(), /Update pending/i);
    assert.equal(editor.element('notice').hidden, true);
});

test('a preview conflict or wrong version leaves previews stale and manual save available', async t => {
    const editor = await open(t);
    editor.edit('5');
    await editor.advance();
    editor.requests[0].respond({ error: 'Conflict' }, { status: 409 });
    await setImmediate();
    editor.edit('12');
    await editor.advance();
    editor.requests[1].respond(preview('12', 'wrong-version'));
    await setImmediate();
    editor.tab('Results');
    assert.equal(editor.cell('A1'), '=Inputs!A1');
    assert.match(editor.chartLabel(), /Update pending/i);
    assert.equal(editor.element('notice').hidden, true);
    editor.save();
    await setImmediate();
    const request = editor.requests[2];
    assert.equal(request.path, api + query);
    assert.equal(request.body.version, 'v1');
    request.respond(view('12', 'v2'));
    await setImmediate();
    assert.equal(editor.cell('A1'), '12.00');
    assert.equal(editor.element('save-status').textContent, 'Saved');
});

test('ordinary edits reuse queued patch byte counts through formatting and history', async t => {
    const editor = await open(t, { ...view(), sheets: [inputs] });
    const first = change('Inputs', 'A1', 'alpha');
    const second = change('Inputs', 'B1', 'beta');
    editor.edit(first.value);
    editor.select(second.address);
    editor.edit(second.value);
    editor.element('bold').click();
    editor.undo();
    editor.redo();
    editor.save();
    await setImmediate();

    const bold = { ...second, format: { bold: true } };
    assert.equal(editor.encoding.instances, 1);
    const [envelope, ...patches] = editor.encoding.inputs;
    assert.deepEqual(envelope, { version: 'v1', changes: [] });
    assert.deepEqual(patches.filter(patch => patch.address !== 'B1'), [first]);
    assert.deepEqual(editor.requests[0].body.changes, [first, bold]);
});

test('the save limit counts exact UTF-8 bytes for escaped text, sheet names and format-only changes', async t => {
    const version = 'v"é';
    const formatted = { ...inputs, cells: [{ address: 'D1', value: 'z'.repeat(32767), formula: null, readOnly: false }] };
    const other = { ...inputs, name: 'Other "é' };
    const editor = await open(t, { ...view('1', version), sheets: [formatted, other] });
    const changes = ['A1', 'B1', 'C1'].map(address => change(inputs.name, address, escapedText));
    for (const { address, value } of changes) {
        editor.select(address);
        editor.edit(value);
    }
    editor.select('D1');
    editor.element('bold').click();
    changes.push({ ...change(inputs.name, 'D1', ''), format: { bold: true }, formatOnly: true });
    editor.tab(other.name);
    editor.edit(escapedText);
    changes.push(change(other.name, 'A1', escapedText), change(other.name, 'B1', ''));
    const last = changes.at(-1);
    last.value = 'x'.repeat(requestLimit - saveBytes(version, changes));
    editor.select(last.address);
    editor.edit(last.value);
    assert.equal(editor.element('notice').hidden, true);
    editor.edit(last.value + 'x');
    assert.match(editor.element('notice-text').textContent, /256 KiB/);
    editor.cancelEdit();
    editor.save();
    await setImmediate();

    assert.equal(editor.requests[0].bytes, requestLimit);
    assert.deepEqual(editor.requests[0].body, { version, changes });
});

test('in-flight undo counts the restored value and the next save checks the returned version', async t => {
    const original = { address: 'A1', value: escapedText, formula: null, readOnly: false };
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells: [original] }] });
    editor.edit('short');
    await editor.advance(1500);
    const [firstSave] = editor.requests;
    assert.deepEqual(firstSave.body.changes, [change(inputs.name, 'A1', 'short')]);
    editor.undo();

    const changes = ['B1', 'C1', 'D1'].map(address => change(inputs.name, address, escapedText));
    for (const { address, value } of changes) {
        editor.select(address);
        editor.edit(value);
    }
    const restored = change(inputs.name, 'A1', escapedText);
    const last = change(inputs.name, 'E1', '');
    changes.push(last, restored);
    last.value = 'x'.repeat(requestLimit - saveBytes('v1', changes));
    editor.select(last.address);
    editor.edit(last.value);
    assert.equal(editor.element('notice').hidden, true);
    editor.edit(last.value + 'x');
    assert.match(editor.element('notice-text').textContent, /256 KiB/);
    editor.cancelEdit();
    assert.equal(editor.encoding.inputs.filter(patch => patch.address === 'A1' && patch.value === escapedText).length, 1);

    const version = 'v2-longer';
    firstSave.respond({ ...view('1', version), sheets: [{ ...inputs, cells: [{ ...original, value: 'short' }] }] });
    await setImmediate();
    editor.save();
    await setImmediate();
    assert.equal(editor.requests.length, 1);
    assert.match(editor.element('notice-text').textContent, /256 KiB/);

    const overage = saveBytes(version, changes) - requestLimit;
    last.value = last.value.slice(0, -overage);
    editor.edit(last.value);
    editor.save();
    await setImmediate();
    assert.equal(editor.requests[1].bytes, requestLimit);
    assert.deepEqual(editor.requests[1].body, { version, changes });
});

test('conditional text rules use priority and clear without changing cell formatting or the save patch', async t => {
    const range = { startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 };
    const cells = [{ address: 'A1', value: 'QUALIFIES', formula: null, rawType: 'string', readOnly: false,
        format: { italic: true, color: '#222222', fill: '#FFFFFF' } }];
    const conditionalFormats = [
        { range, priority: 3, text: 'Qualifies', fill: '#FF0000', italic: false },
        { range, priority: 1, text: 'Qualifies', fill: '#D9EDE1', bold: true },
        { range, priority: 2, text: 'Qualifies', color: '#155346', stopIfTrue: true },
        { range, priority: 4, text: 'Below', fill: '#F7E5D8', color: '#783D2C' },
    ];
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout: { conditionalFormats } }] });
    const cell = editor.element('cell-A1');
    const property = name => cell.style.getPropertyValue(name);
    assert.equal(property('--conditional-fill'), '#D9EDE1');
    assert.equal(property('--conditional-color'), '#155346');
    assert.equal(property('--conditional-weight'), 'bold');
    assert.equal(property('--conditional-italic'), '');
    assert.equal(property('--cell-fill'), '#FFFFFF');
    assert.equal(cell.style.fontStyle, 'italic');

    editor.edit('Below');
    assert.equal(property('--conditional-fill'), '#F7E5D8');
    assert.equal(property('--conditional-weight'), '');
    editor.edit('');
    assert.equal(cell.classList.contains('has-conditional-style'), false);
    assert.equal(cell.classList.contains('has-conditional-fill'), false);
    assert.equal(property('--conditional-fill'), '');
    assert.equal(property('--cell-fill'), '#FFFFFF');
    assert.equal(cell.classList.contains('active'), true);
    assert.equal(cell.getAttribute('aria-selected'), 'true');
    assert.equal(editor.element('cell-A1'), cell);

    editor.undo();
    assert.equal(property('--conditional-fill'), '#F7E5D8');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[0].body.changes, [change('Inputs', 'A1', 'Below')]);
});

test('conditional formula styles and bars use live previews, including offscreen extrema', async t => {
    const status = { startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 };
    const data = { startRow: 1, startColumn: 2, endRow: 20, endColumn: 2 };
    const conditionalFormats = [
        { range: status, priority: 1, text: 'Qualifies', fill: '#D9EDE1' },
        { range: status, priority: 2, text: 'Below', fill: '#F7E5D8' },
        { range: data, priority: 3, dataBar: { color: '#9BD2C1', minLength: 10, maxLength: 90 } },
    ];
    const cells = [formulaCell('A1', 'Qualifies', { resultType: 'text' }),
        formulaCell('B1', '10'), formulaCell('B2', '20'), formulaCell('B20', '30'),
        { address: 'B3', value: '9000', formula: null, rawType: 'string', readOnly: false }];
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout: { conditionalFormats } }] });
    const statusCell = editor.element('cell-A1');
    const second = editor.element('cell-B2');
    const length = () => second.style.getPropertyValue('--data-bar-width');
    assert.equal(editor.element('cell-B20'), null);
    assert.equal(editor.element('cell-B3').classList.contains('has-data-bar'), false);
    assert.equal(statusCell.style.getPropertyValue('--conditional-fill'), '#D9EDE1');
    assert.equal(length(), '50%');

    editor.select('D1');
    editor.edit('change');
    assert.equal(statusCell.classList.contains('has-conditional-fill'), false);
    assert.equal(second.classList.contains('has-data-bar'), false);
    await editor.advance();
    editor.requests[0].respond({ version: 'v1', sheets: [{ name: 'Inputs', cells: [
        { address: 'A1', value: 'Below', resultType: 'text' },
        { address: 'B1', value: '10', resultType: 'number' },
        { address: 'B2', value: '20', resultType: 'number' },
        { address: 'B20', value: '50', resultType: 'number' },
    ] }] });
    await setImmediate();
    assert.equal(statusCell.style.getPropertyValue('--conditional-fill'), '#F7E5D8');
    assert.equal(length(), '30%');
    assert.equal(second.style.getPropertyValue('--data-bar-color'), '#9BD2C1');
    assert.equal(editor.element('cell-B2'), second);
    assert.equal(editor.element('grid').getAttribute('aria-activedescendant'), 'cell-D1');

    editor.undo();
    assert.equal(statusCell.style.getPropertyValue('--conditional-fill'), '#D9EDE1');
    assert.equal(length(), '50%');
});

test('numeric cell comparisons use raw numbers and inclusive between boundaries', async t => {
    const cases = [
        ['equal', [false, true, false]],
        ['notEqual', [true, false, true]],
        ['lessThan', [true, false, false]],
        ['lessThanOrEqual', [true, true, false]],
        ['greaterThan', [false, false, true]],
        ['greaterThanOrEqual', [false, true, true]],
        ['between', [false, true, true]],
        ['notBetween', [true, false, false]],
    ];
    const conditionalFormats = [];
    const cells = [];
    for (const [index, [operator]] of cases.entries()) {
        const row = index + 1;
        const comparison = { operator, first: 10 };
        if (operator === 'between' || operator === 'notBetween') comparison.second = 11;
        conditionalFormats.push({ range: { startRow: row, endRow: row, startColumn: 1, endColumn: 6 },
            priority: row, comparison, fill: '#D9EDE1' });
        for (const [column, value] of [['A', '9'], ['B', '10'], ['C', '11'], ['D', '10'], ['E', '1']]) {
            const rawType = column === 'D' ? 'string' : column === 'E' ? 'boolean' : 'number';
            cells.push({ address: column + row, value, rawType, formula: null, readOnly: false });
        }
    }
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout: { conditionalFormats } }] });
    for (const [index, [operator, expected]] of cases.entries()) {
        const styled = [...'ABCDEF'].map(column =>
            editor.element('cell-' + column + (index + 1)).classList.contains('has-conditional-fill'));
        assert.deepEqual(styled, [...expected, false, false, false], operator);
    }
});

test('color scales recalculate offscreen percentiles and extrema for visible cells', async t => {
    const range = column => ({ startRow: 1, endRow: 20, startColumn: column, endColumn: column });
    const minimum = { kind: 'min', color: '#000000' };
    const maximum = { kind: 'max', color: '#FFFFFF' };
    const conditionalFormats = [
        { range: range(1), priority: 1,
            colorScale: { minimum, midpoint: { kind: 'percentile', value: 50, color: '#00FF00' }, maximum } },
        { range: range(2), priority: 2, colorScale: { minimum, maximum } },
        { range: range(2), priority: 3, comparison: { operator: 'greaterThanOrEqual', first: 20 }, color: '#155346' },
    ];
    const cells = [['A1', '20'], ['A2', '0'], ['A3', '30'], ['B1', '20'], ['B2', '0']].map(([address, value]) =>
        ({ address, value, rawType: 'number', formula: null, readOnly: false }));
    cells.push(formulaCell('A20', '10'), formulaCell('B20', '40', { format: { fill: '#ABCDEF' } }),
        { address: 'A4', value: '9000', rawType: 'string', formula: null, readOnly: false },
        formulaCell('B3', '#VALUE!', { resultType: 'error' }));
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout: { conditionalFormats } }] });
    const first = editor.element('cell-A1');
    const second = editor.element('cell-B1');
    const fill = cell => cell.style.getPropertyValue('--conditional-fill');
    assert.equal(editor.element('cell-A20'), null);
    assert.equal(fill(first), '#55FF55');
    assert.equal(fill(second), '#808080');
    assert.equal(fill(editor.element('cell-A4')), '');
    const formula = editor.element('cell-B3');
    assert.equal(fill(formula), '');
    assert.equal(formula.style.getPropertyValue('--conditional-color'), '');
    assert.equal(second.style.getPropertyValue('--conditional-color'), '#155346');

    editor.select('D1');
    editor.edit('change');
    assert.equal(fill(first), '#00FF00');
    assert.equal(fill(second), '#FFFFFF');
    await editor.advance();
    editor.requests[0].respond({ version: 'v1', sheets: [{ name: 'Inputs', cells: [
        { address: 'A20', value: '80', resultType: 'number' },
        { address: 'B20', value: '80', resultType: 'number' },
        { address: 'B3', value: '30', resultType: 'number' },
    ] }] });
    await setImmediate();
    assert.equal(fill(first), '#00CC00');
    assert.equal(fill(second), '#404040');
    assert.equal(fill(formula), '#606060');
    assert.equal(formula.style.getPropertyValue('--conditional-color'), '#155346');
    assert.equal(editor.element('cell-B1'), second);

    editor.undo();
    assert.equal(fill(first), '#55FF55');
    assert.equal(fill(second), '#808080');
    assert.equal(formula.style.getPropertyValue('--conditional-color'), '');
});

test('fixed color scales clamp and blend while unsupported scales leave later rules active', async t => {
    const range = (column, endRow = 1) => ({ startRow: 1, endRow, startColumn: column, endColumn: column });
    const minimum = { kind: 'num', value: -10, color: '#000000' };
    const midpoint = { kind: 'num', value: 0, color: '#00FF00' };
    const maximum = { kind: 'num', value: 10, color: '#FFFFFF' };
    const conditionalFormats = [
        { range: range(1, 5), priority: 7, comparison: { operator: 'greaterThan', first: -25 }, color: '#333333' },
        { range: range(1, 5), priority: 5, colorScale: { minimum, midpoint, maximum } },
        { range: range(1), priority: 3, comparison: { operator: 'equal', first: -20 }, stopIfTrue: true, fill: '#123456' },
        { range: range(2), priority: 2, stopIfTrue: true, colorScale: { minimum: { ...minimum, kind: 'min' }, midpoint, maximum } },
        { range: range(2), priority: 6, comparison: { operator: 'equal', first: 20 }, fill: '#AA0000' },
        { range: range(3), priority: 4, stopIfTrue: true, colorScale: { minimum, maximum: { ...maximum, kind: 'formula' } } },
        { range: range(3), priority: 8, comparison: { operator: 'equal', first: 20 }, fill: '#0000AA' },
        { range: { startRow: 1, endRow: 500, startColumn: 1, endColumn: 20 }, priority: 1,
            stopIfTrue: true, colorScale: { minimum, maximum } },
    ];
    const cells = [['A1', '-20'], ['A2', '-5'], ['A3', '0'], ['A4', '5'], ['A5', '20'], ['B1', '20'], ['C1', '20']]
        .map(([address, value]) => ({ address, value, rawType: 'number', formula: null, readOnly: false,
            format: { fill: '#ABCDEF' } }));
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout: { conditionalFormats } }] });
    const property = (address, name) => editor.element('cell-' + address).style.getPropertyValue(name);
    const fill = address => property(address, '--conditional-fill');
    assert.deepEqual(['A1', 'A2', 'A3', 'A4', 'A5', 'B1', 'C1'].map(fill),
        ['#123456', '#008000', '#00FF00', '#80FF80', '#FFFFFF', '#AA0000', '#0000AA']);
    assert.equal(property('A1', '--conditional-color'), '');
    assert.equal(property('A2', '--conditional-color'), '#333333');

    editor.edit('-30');
    assert.equal(fill('A1'), '#000000');
    editor.edit('text');
    assert.equal(fill('A1'), '');
    assert.equal(property('A1', '--cell-fill'), '#ABCDEF');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[0].body.changes, [change('Inputs', 'A1', 'text')]);
});
