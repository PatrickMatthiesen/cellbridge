import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertNotSameNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'workbook-client.js', 'workbook-charts.js', 'editor-session.js',
    'workbook-formulas.js', 'workbook.js',
].map(readAsset));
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
    closeAfterTest(t, window);
    const { document } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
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
        formulaResult: () => element('formula-result-status').textContent,
        calculationHint: () => element('sheet-calculation-status').textContent,
        undo: () => key(grid, 'z', true),
        redo: () => key(grid, 'y', true),
        save: () => key(document, 's', true),
    };
}

test('one invalid formula preserves unrelated results and offers a direct route to correct it', async t => {
    const editor = await open(t);
    editor.select('D2');
    editor.edit('=MONTH(C2');
    await editor.advance();
    assert.equal(editor.requests[0].body.isolateInvalidFormulas, true);
    const result = preview('6');
    result.sheets[0].cells.push({ address: 'D2', value: '#VALUE!', resultType: 'error' });
    result.sheets[0].invalidFormulas = ['D2'];
    editor.requests[0].respond(result);
    await setImmediate();
    assert.equal(editor.cell('D2'), '#VALUE!');
    assert.equal(editor.element('cell-D2').getAttribute('aria-invalid'), 'true');
    editor.tab('Results');
    assert.equal(editor.cell('A1'), '6.00');
    assert.match(editor.element('notice-text').textContent, /Inputs!D2 is missing a closing parenthesis/);
    await editor.advance(1500);
    editor.save();
    await setImmediate();
    assert.equal(editor.requests.length, 1);
    assert.equal(editor.element('save-status').textContent, 'Fix formula');
    editor.element('fix-formula').click();
    assertSameNode(editor.document.activeElement, editor.value);
    assert.equal(editor.value.value, '=MONTH(C2');
    assert.equal(editor.value.selectionStart, editor.value.value.length);
    editor.edit('=MONTH(C2)');
    assert.equal(editor.element('fix-formula').hidden, true);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1).body, { version: 'v1', changes: [
        { sheet: 'Inputs', address: 'D2', value: '=MONTH(C2)', formula: true }
    ] });
});

test('a rejected formula save before preview allows correcting the draft and autosaving again', async t => {
    const editor = await open(t);
    editor.edit('=SUM("(",');
    editor.save();
    await setImmediate();
    editor.requests[0].respond({ error: 'Invalid formula', sheet: 'Inputs', address: 'A1' }, { status: 422 });
    await setImmediate();
    assert.match(editor.element('notice-text').textContent, /Inputs!A1 is missing a closing parenthesis/);
    editor.edit('=SUM(1,2)');
    await editor.advance(1500);
    assert.equal(editor.requests.at(-1).path, api + query);
    assert.equal(editor.requests.at(-1).body.changes[0].value, '=SUM(1,2)');
});

for (const date1904 of [false, true]) {
    test('a typed calendar date is sent as an Excel serial for MONTH, date1904=' + date1904, async t => {
        const initial = view();
        initial.sheets[0] = { ...inputs, date1904 };
        const editor = await open(t, initial);
        editor.select('C2');
        editor.edit('24-02-2026');
        assert.equal(editor.cell('C2'), '2026-02-24');
        editor.select('D2');
        editor.edit('=MONTH(C2)');
        editor.select('E2');
        editor.edit('2026-02-30');
        editor.select('F2');
        editor.edit("'2026-02-24");
        editor.save();
        await setImmediate();
        const serial = (Date.UTC(2026, 1, 24) - (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30))) / 86400000;
        assert.deepEqual(editor.requests.at(-1).body.changes, [
            { ...change('Inputs', 'C2', String(serial)), format: { numberFormat: 'date' } },
            { ...change('Inputs', 'D2', '=MONTH(C2)'), formula: true },
            change('Inputs', 'E2', '2026-02-30'),
            { ...change('Inputs', 'F2', '2026-02-24'), literalType: 'string' }
        ]);
    });
}

test('fixed imported results remain visible and read-only during previews', async t => {
    const fixedFormula = '=IFERROR(__xludf.DUMMYFUNCTION("opaque"&" text"),1100.0)';
    const initial = view();
    initial.sheets[0] = { ...inputs, cells: [
        formulaCell('B1', '1100', { formula: fixedFormula, readOnly: true, fixedImportedResult: true }),
    ] };
    initial.sheets[1].cells = [
        formulaCell('A1', '1101', { formula: '=Inputs!A1+B1' }),
        formulaCell('B1', '1100', { formula: fixedFormula, readOnly: true, fixedImportedResult: true }),
        formulaCell('D1', '', { formula: '=IFERROR(__xludf.DUMMYFUNCTION("opaque"),"")',
            resultType: 'text', readOnly: true, fixedImportedResult: true }),
    ];
    const editor = await open(t, initial);
    assert.equal(editor.calculationHint(), '3 imported results in this workbook do not recalculate.');
    assert.doesNotMatch(editor.calculationHint(), /may need Excel/);
    editor.tab('Results');
    editor.select('B1');
    assert.equal(editor.value.value, fixedFormula);
    assert.equal(editor.value.readOnly, true);
    assert.equal(editor.cell('B1'), '1100');
    assert.match(editor.formulaResult(), /fixed imported result/);
    editor.select('B1:C1');
    editor.element('fill-right').click();
    assert.match(editor.element('notice-text').textContent, /read-only cell B1/);
    assert.equal(editor.cell('C1'), '');
    editor.select('C1');
    editor.edit(fixedFormula);
    assert.match(editor.element('notice-text').textContent, /Fixed imported results are read-only/);
    editor.cancelEdit();
    assert.equal(editor.cell('C1'), '');

    editor.tab('Inputs');
    editor.edit('4');
    editor.tab('Results');
    editor.select('D1');
    assert.equal(editor.cell('B1'), '1100');
    assert.equal(editor.cell('D1'), '');
    assert.match(editor.formulaResult(), /fixed imported result/);
    assert.match(editor.calculationHint(), /preview pending/);
    await editor.advance();
    assert.deepEqual(editor.requests[0].body.changes, [change('Inputs', 'A1', '4')]);
    editor.requests[0].respond(preview('1104'));
    await setImmediate();
    assert.equal(editor.cell('A1'), '1104');
    assert.equal(editor.cell('B1'), '1100');
    assert.equal(editor.cell('D1'), '');
    assert.match(editor.formulaResult(), /fixed imported result/);
    assert.equal(editor.calculationHint(), '3 imported results in this workbook do not recalculate.');
});

test('saved and unavailable formula results are marked before a validated input changes', async t => {
    const initial = view();
    initial.sheets[0] = { ...inputs, layout: { validations: [{
        ranges: [{ startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 }],
        minimum: 0, maximum: 10, allowBlank: true
    }] } };
    initial.sheets[1].cells.push(
        formulaCell('C1', '', { formula: '=C1', calculated: false, resultType: null }),
        formulaCell('D1', '', { resultType: 'blank' }),
        formulaCell('E1', '', { formula: '=UNSUPPORTED()', calculated: false, resultType: 'blank' })
    );
    const editor = await open(t, initial);
    assert.match(editor.calculationHint(), /may need Excel/);
    assert.equal(editor.formulaResult(), '');
    assert.equal(editor.element('input-navigation').hidden, false);
    assert.match(editor.value.getAttribute('aria-describedby'), /cell-state/);
    assert.equal(editor.requests.length, 0);

    editor.tab('Results');
    editor.select('B1');
    assert.equal(editor.cell('B1'), 'cache');
    assert.equal(editor.value.value, '=UNSUPPORTED()');
    assert.match(editor.formulaResult(), /saved in the workbook/);
    assert.match(editor.value.getAttribute('aria-describedby'), /formula-result-status/);
    assert.equal(editor.element('cell-B1').classList.contains('limited-result'), true);

    editor.select('C1');
    assert.equal(editor.cell('C1'), '=C1');
    assert.equal(editor.value.value, '=C1');
    assert.match(editor.formulaResult(), /unavailable/);
    assert.equal(editor.element('cell-C1').classList.contains('limited-result'), true);

    editor.select('D1');
    assert.equal(editor.cell('D1'), '');
    assert.equal(editor.formulaResult(), '');
    assert.equal(editor.element('cell-D1').classList.contains('limited-result'), false);

    editor.select('E1');
    assert.equal(editor.cell('E1'), '');
    assert.match(editor.formulaResult(), /saved in the workbook/);
    assert.equal(editor.element('cell-E1').classList.contains('limited-result'), true);
});

test('only omitted results are marked after a usable preview, including on an initially supported sheet', async t => {
    const initial = view();
    initial.sheets[1].cells = [formulaCell('A1', '1'), formulaCell('B1', '1')];
    const editor = await open(t, initial);
    assert.equal(editor.calculationHint(), '');
    editor.edit('5');
    assert.match(editor.calculationHint(), /preview pending/);
    editor.tab('Results');
    assert.equal(editor.cell('A1'), '1');
    assert.match(editor.formulaResult(), /Updating formula/);
    assert.equal(editor.element('grid').classList.contains('preview-unresolved'), true);
    await editor.advance();
    assert.match(editor.formulaResult(), /Updating formula/);

    const result = preview('');
    result.sheets[1].cells[0].resultType = 'blank';
    editor.requests[0].respond(result);
    await setImmediate();
    assert.equal(editor.cell('A1'), '');
    assert.equal(editor.formulaResult(), '');
    assert.equal(editor.element('cell-A1').classList.contains('limited-result'), false);
    assert.equal(editor.element('grid').classList.contains('preview-unresolved'), false);
    assert.match(editor.calculationHint(), /may need Excel/);
    editor.select('B1');
    assert.equal(editor.cell('B1'), '=Inputs!A1');
    assert.match(editor.formulaResult(), /unavailable/);
    assert.equal(editor.element('cell-B1').classList.contains('limited-result'), true);

    editor.tab('Inputs');
    editor.edit('6');
    editor.tab('Results');
    assert.equal(editor.cell('A1'), '');
    assert.equal(editor.cell('B1'), '=Inputs!A1');
    assert.equal(editor.element('cell-B1').classList.contains('updating-result'), false);
    editor.undo();
    editor.undo();
    editor.tab('Results');
    assert.equal(editor.cell('B1'), '1');
    assert.equal(editor.element('cell-B1').classList.contains('limited-result'), false);
    assert.equal(editor.calculationHint(), '');
});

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
    assert.equal(editor.cell('A1'), '1.00');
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
    assertSameNode(editor.element('cell-A1'), formula);
    assertSameNode(formula.firstElementChild, formulaLabel);
    assertSameNode(formula.parentElement, row);
    assertSameNode(editor.element('cell-B1'), unchanged);
    assertSameNode(editor.element('cell-C1'), cached);
    assert.equal(cached.textContent, '12');
    assert.equal(cached.getAttribute('aria-readonly'), 'true');
    assert.equal(cached.classList.contains('numeric'), true);
    assert.equal(formula.classList.contains('match'), true);
    assert.equal(editor.element('find-result').textContent, '1 of 1');
    assert.equal(editor.element('grid').getAttribute('aria-activedescendant'), 'cell-A1');
    assert.doesNotMatch(editor.chartLabel(), /pending|saved/i);
    assert.notEqual(editor.element('workbook-charts').querySelector('circle[r="3"]').getAttribute('cy'), savedPoint);
    assert.equal(editor.value.value, 'draft');
    assertSameNode(editor.document.activeElement, editor.value);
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

async function gridStyles({ document, element }) {
    const style = document.createElement('style');
    style.textContent = await readAsset('workbook.css');
    document.head.append(style);
    return key => document.defaultView.getComputedStyle(element('cell-' + key));
}

test('white fill hides shared gridlines on all sides and No fill restores only unfilled edges', async t => {
    const cells = [{ address: 'C2', value: '', formula: null, readOnly: false, format: { fill: '#FFFF00' } }];
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells }] });
    const { document, element } = editor;
    const paint = await gridStyles(editor);
    const hidden = 'rgba(0, 0, 0, 0)';
    const line = paint('A1').borderRightColor;
    assert.notEqual(line, hidden);
    const edges = () => [paint('A2').borderRightColor, paint('B1').borderBottomColor,
        paint('B2').borderRightColor, paint('B2').borderBottomColor];
    const clear = [line, line, hidden, line];
    assert.deepEqual(edges(), clear);
    editor.select('B2');
    const picker = element('fill-color');
    picker.value = '#ffffff';
    picker.dispatchEvent(new document.defaultView.Event('change', { bubbles: true }));
    assert.equal(element('cell-B2').style.getPropertyValue('--cell-fill'), '#FFFFFF');
    assert.deepEqual(edges(), Array(4).fill(hidden));
    assert.equal(paint('A2').borderBottomColor, line);
    assert.equal(paint('B1').borderRightColor, line);
    element('no-fill').click();
    assert.deepEqual(edges(), clear);
    editor.undo();
    assert.deepEqual(edges(), Array(4).fill(hidden));
    editor.undo();
    assert.deepEqual(edges(), clear);
    editor.redo();
    assert.deepEqual(edges(), Array(4).fill(hidden));
});

test('conditional fill preserves authored borders on both sides of shared edges', async t => {
    const cells = [{ address: 'B2', value: 'yes', formula: null, readOnly: false, rawType: 'string', appearanceId: 1 },
        { address: 'A2', value: 'left', formula: null, readOnly: false, appearanceId: 2 }];
    const layout = {
        appearances: [{}, { left: '2px dashed #008800', bottom: '3px solid #0000FF' }, { right: '1px solid #FF0000' }],
        conditionalFormats: [{ range: { startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 },
            priority: 1, text: 'yes', fill: '#FFFFFF' }]
    };
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout }] });
    const paint = await gridStyles(editor);
    assert.equal(paint('A2').borderRightColor, 'rgb(255, 0, 0)');
    assert.equal(paint('B2').borderLeftColor, 'rgb(0, 136, 0)');
    assert.equal(paint('B2').borderBottomColor, 'rgb(0, 0, 255)');
    assert.equal(paint('B1').borderBottomColor, 'rgba(0, 0, 0, 0)');
    editor.select('B2');
    editor.edit('no');
    assert.equal(paint('B1').borderBottomColor, paint('A1').borderBottomColor);
    editor.undo();
    assert.equal(paint('B1').borderBottomColor, 'rgba(0, 0, 0, 0)');
});

test('hidden gridlines and print preview keep authored borders when a fill is cleared', async t => {
    const cells = [{ address: 'A1', value: 'text', formula: null, readOnly: false, appearanceId: 1 },
        { address: 'B1', value: 'white', formula: null, readOnly: false, format: { fill: '#FFFFFF' } }];
    const layout = { showGridLines: false, appearances: [{}, { bottom: '2px solid #0000FF' }] };
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout }] });
    const paint = await gridStyles(editor);
    editor.select('B1');
    editor.element('no-fill').click();
    assert.equal(paint('A1').borderRightColor, 'rgba(0, 0, 0, 0)');
    assert.equal(paint('A1').borderBottomColor, 'rgb(0, 0, 255)');
    editor.undo();
    editor.element('print').click();
    const printed = editor.element('print-pages').querySelector('.cell');
    const style = editor.document.defaultView.getComputedStyle(printed);
    assert.equal(style.borderRightColor, 'rgba(0, 0, 0, 0)');
    assert.equal(style.borderBottomColor, 'rgb(0, 0, 255)');
});

test('merged and table fills follow visible neighbors across hidden rows and viewport changes', async t => {
    const cells = [{ address: 'C3', value: 'merged', formula: null, readOnly: false, format: { fill: '#FFFFFF' } }];
    const layout = {
        frozenRows: 1, frozenColumns: 1, rowHeights: { 2: 0 },
        merges: [{ startRow: 3, startColumn: 3, endRow: 4, endColumn: 4 },
            { startRow: 3, startColumn: 2, endRow: 5, endColumn: 2 }],
        tables: [{ name: 'Table', style: 'TableStyleMedium2', header: true, showRowStripes: true,
            range: { startRow: 6, startColumn: 3, endRow: 8, endColumn: 4 } }]
    };
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout }] });
    const { element } = editor;
    const has = (key, name) => element('cell-' + key).classList.contains(name);
    assert.ok(has('C1', 'hide-grid-bottom') && has('D1', 'hide-grid-bottom'));
    assert.ok(has('A3', 'freeze-right'));
    assert.ok(element('cell-C1').parentElement.classList.contains('freeze-bottom'));
    assert.ok(has('B3', 'hide-grid-right'));
    assert.match(element('cell-B3').style.getPropertyValue('--grid-right'), /transparent 0px 40px/);
    assert.ok(has('C5', 'hide-grid-bottom') && has('B8', 'hide-grid-right'));
    editor.select('A100');
    assertNoNode(element('cell-C3'));
    assert.equal(has('C1', 'hide-grid-bottom'), false);
    editor.select('C3');
    assert.ok(has('C1', 'hide-grid-bottom'));
    element('no-fill').click();
    assert.equal(has('C1', 'hide-grid-bottom'), false);
    assert.equal(has('B3', 'hide-grid-right'), false);
    assert.equal(element('cell-B3').style.getPropertyValue('--grid-right'), '');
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

    assertSameNode(editor.element('cell-A1'), anchor);
    assertSameNode(anchor.firstElementChild, label);
    assertSameNode(anchor.parentElement, row);
    assertSameNode(editor.element('cell-C1'), neighbour);
    assertNoNode(editor.element('cell-B2'));
    assert.deepEqual([anchor.style.left, anchor.style.width, anchor.style.height], [left, width, height]);
    assert.equal(anchor.getAttribute('aria-rowspan'), '2');
    assert.equal(anchor.getAttribute('aria-colspan'), '2');
    assert.equal(anchor.getAttribute('aria-selected'), 'true');
    assert.equal(anchor.classList.contains('active'), true);
    assert.equal(editor.element('selection').getAttribute('style'), selection);
});

test('unchanged formula results stay visible through a second edit and clear when its preview fails', async t => {
    const cells = [formulaCell('B1', '4'), cachedCell('C1', '6')];
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells }] });
    const formula = editor.element('cell-B1');
    const label = formula.firstElementChild;
    const cached = editor.element('cell-C1');
    editor.find('12');
    editor.edit('3');
    assert.equal(formula.textContent, '4');
    assert.equal(cached.textContent, '');
    await editor.advance();
    editor.requests[0].respond({ version: 'v1', sheets: [{ name: 'Inputs', cells: [
        { address: 'B1', value: '12', resultType: 'number' },
        { address: 'C1', value: '18', resultType: 'number' },
    ] }] });
    await setImmediate();
    assert.equal(formula.textContent, '12');
    assert.equal(cached.textContent, '18');
    assert.equal(formula.classList.contains('match'), true);

    const observer = new editor.document.defaultView.MutationObserver(() => {});
    observer.observe(label, { childList: true });
    editor.edit('4');
    assert.equal(formula.textContent, '12');
    assert.equal(observer.takeRecords().length, 0);
    observer.disconnect();
    assert.equal(formula.classList.contains('updating-result'), true);
    assert.match(formula.getAttribute('aria-description'), /Updating formula. Showing the previous result/);
    assert.equal(cached.textContent, '');
    assert.equal(formula.classList.contains('match'), false);
    assert.equal(editor.element('find-result').textContent, 'No matches');
    editor.select('B1:C1');
    assert.match(editor.formulaResult(), /Updating formula/);
    assert.equal(editor.element('summary').textContent, 'Count: 1');
    await editor.advance();
    editor.requests[1].reject(new Error('Network failed'));
    await setImmediate();
    assert.equal(formula.textContent, '=Inputs!A1');
    assert.equal(formula.classList.contains('updating-result'), false);
    assert.equal(formula.getAttribute('aria-description'), null);
    assert.match(editor.formulaResult(), /preview failed/);

    editor.undo();
    editor.undo();
    assertSameNode(editor.element('cell-B1'), formula);
    assertSameNode(formula.firstElementChild, label);
    assertSameNode(editor.element('cell-C1'), cached);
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
    first.reject(new Error('Aborted preview'));
    await setImmediate();
    assert.equal(editor.cell('A1'), '12.00');
    assert.equal(editor.formulaResult(), '');
    assert.doesNotMatch(editor.calculationHint(), /failed|pending|stale/);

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
    assert.match(editor.calculationHint(), /Waiting for the workbook save to update formulas/);
    editor.tab('Results');
    assert.equal(editor.cell('A1'), '1.00');
    assert.match(editor.formulaResult(), /Updating formula/);
    editor.tab('Inputs');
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

test('ordinary save updates formula results and conditional ranges in the scrolled viewport in place', async t => {
    const merge = { startRow: 24, endRow: 25, startColumn: 13, endColumn: 14 };
    const initial = { ...view(), sheets: [{ ...inputs, layout: { merges: [merge], conditionalFormats: [{
        range: { startRow: 25, endRow: 44, startColumn: 12, endColumn: 12 }, priority: 1,
        dataBar: { color: '#9BD2C1', minLength: 10, maxLength: 90 },
    }] }, cells: [formulaCell('L25', '20'), formulaCell('L26', '10'), formulaCell('L44', '30'),
        { address: 'M24', value: 'Merged', formula: null, rawType: 'string', readOnly: true }] }] };
    const editor = await open(t, initial);
    editor.select('N27');
    editor.select('L24');
    const grid = editor.element('grid');
    const scroll = [grid.scrollLeft, grid.scrollTop];
    assert.ok(scroll.every(offset => offset > 0));
    const input = editor.element('cell-L24');
    const row = input.parentElement;
    const formula = editor.element('cell-L25');
    const label = formula.firstElementChild;
    const merged = editor.element('cell-M24');
    assert.equal(formula.style.getPropertyValue('--data-bar-width'), '50%');
    assertNoNode(editor.element('cell-L44'));

    editor.edit('5');
    await editor.advance();
    await editor.advance(1300);
    const [previewRequest, saveRequest] = editor.requests;
    assert.equal(previewRequest.signal.aborted, true);
    editor.edit('draft', true);
    editor.value.setSelectionRange(1, 3);
    const saved = structuredClone(initial);
    saved.version = 'v2';
    saved.sheets[0].cells.push({ address: 'L24', value: '5', formula: null, rawType: 'number', readOnly: false });
    saved.sheets[0].cells.find(cell => cell.address === 'L25').value = '30';
    saved.sheets[0].cells.find(cell => cell.address === 'L44').value = '90';
    saveRequest.respond(saved);
    await setImmediate();

    assertSameNode(editor.element('cell-L24'), input);
    assertSameNode(input.parentElement, row);
    assert.equal(input.textContent, '5');
    assertSameNode(editor.element('cell-L25'), formula);
    assertSameNode(formula.firstElementChild, label);
    assert.equal(formula.textContent, '30');
    assert.equal(formula.style.getPropertyValue('--data-bar-width'), '30%');
    assert.equal(formula.classList.contains('limited-result'), false);
    assertSameNode(editor.element('cell-M24'), merged);
    assert.equal(merged.getAttribute('aria-colspan'), '2');
    assert.equal(merged.getAttribute('aria-readonly'), 'true');
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], scroll);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-L24');
    assertSameNode(editor.document.activeElement, editor.value);
    assert.equal(editor.value.value, 'draft');
    assert.deepEqual([editor.value.selectionStart, editor.value.selectionEnd], [1, 3]);
});

test('zoom and repeated previews reuse the chart signature for a loaded snapshot', async t => {
    const editor = await open(t);
    editor.tab('Results');
    const { JSON } = editor.document.defaultView;
    const stringify = t.mock.method(JSON, 'stringify');
    editor.element('zoom-in').click();
    editor.element('zoom-out').click();
    editor.tab('Inputs');
    editor.edit('5');
    editor.tab('Results');
    assert.match(editor.chartLabel(), /pending/i);
    const serialized = stringify.mock.calls.map(call => call.arguments[0]);
    assert.equal(serialized.some(value => value?.series || value?.[0]?.series), false);
});

test('a pending edit updates the chart status in place and leaves unchanged cell layout alone on save', async t => {
    const initial = view('1', 'v2');
    const editor = await open(t, initial);
    editor.tab('Results');
    const chart = editor.element('workbook-charts').firstElementChild;
    const graphic = chart.querySelector('svg');
    const untouched = editor.element('cell-D4');
    const changes = [];
    const observer = new editor.document.defaultView.MutationObserver(records => changes.push(...records));
    observer.observe(untouched, { subtree: true, attributes: true, childList: true });

    editor.select('C1');
    editor.edit('memo');
    assert.match(editor.chartLabel(), /pending/i);
    assert.ok(graphic.isConnected);
    await editor.advance();
    editor.requests[0].respond(preview('1', 'v2'));
    await setImmediate();
    assert.doesNotMatch(editor.chartLabel(), /pending/i);
    assert.ok(graphic.isConnected);

    editor.save();
    await setImmediate();
    const saved = view('1', 'v3');
    saved.sheets[1].cells.push({ address: 'C1', value: 'memo', rawType: 'string', readOnly: false });
    editor.requests[1].respond(saved);
    await setImmediate();
    observer.disconnect();
    assert.equal(editor.cell('C1'), 'memo');
    assertSameNode(editor.element('workbook-charts').querySelector('svg'), graphic);
    assertSameNode(editor.element('cell-D4'), untouched);
    assert.deepEqual(changes.map(r => r.attributeName ?? r.type), []);
});

test('saving keeps the selected chart and its focus when only a sibling chart changes', async t => {
    const initial = view();
    initial.sheets[1].charts.push({ ...chart(10, true), title: 'Other' });
    const editor = await open(t, initial);
    editor.edit('5');
    editor.tab('Results');
    await editor.advance();
    const result = preview('5');
    result.sheets[1].charts.push({ ...chart(20, false), title: 'Other' });
    editor.requests[0].respond(result);
    await setImmediate();
    const layer = editor.element('workbook-charts');
    const [total, other] = layer.children;
    const graphic = total.querySelector('svg');
    const select = total.querySelector('.chart-select');
    select.click();
    select.focus();

    editor.save();
    await setImmediate();
    const saved = view('5', 'v2');
    saved.sheets[1].charts.push({ ...chart(40, false), title: 'Other' });
    editor.requests[1].respond(saved);
    await setImmediate();

    assertSameNode(layer.firstElementChild, total);
    assertSameNode(total.querySelector('svg'), graphic);
    assertSameNode(editor.document.activeElement, select);
    assert.equal(select.getAttribute('aria-pressed'), 'true');
    assert.equal(total.querySelector('.chart-delete').disabled, false);
    assertNotSameNode(layer.lastElementChild, other);
    assert.notEqual(layer.lastElementChild.querySelector('circle[r="3"]').getAttribute('cy'),
        other.querySelector('circle[r="3"]').getAttribute('cy'));
});

test('a format save can add and renumber equivalent styles without rebuilding the viewport', async t => {
    const regular = { fontSize: 11, wrap: false };
    const initial = { ...view(), sheets: [{ ...inputs, layout: { appearances: { 0: regular } } }] };
    const editor = await open(t, initial);
    const cell = editor.element('cell-A1');
    const neighbour = editor.element('cell-B1');
    editor.element('bold').click();
    editor.save();
    await setImmediate();
    const saved = structuredClone(initial);
    saved.version = 'v2';
    saved.sheets[0].layout.appearances[3] = { ...regular, numberCode: null };
    saved.sheets[0].cells.push({ address: 'A1', rawType: 'blank', value: '', formula: null, readOnly: false,
        appearanceId: 3, format: { bold: true } });
    editor.requests[0].respond(saved);
    await setImmediate();
    assertSameNode(editor.element('cell-A1'), cell);
    assert.equal(cell.style.fontWeight, 'bold');
    assertSameNode(editor.element('cell-B1'), neighbour);
    editor.undo();
    editor.save();
    await setImmediate();
    editor.requests[1].respond({ ...initial, version: 'v3' });
    await setImmediate();
    assertSameNode(editor.element('cell-A1'), cell);
    assert.equal(cell.style.fontWeight, '');
    assertSameNode(editor.element('cell-B1'), neighbour);
});

test('a changed visible appearance is painted even when the style index stays the same', async t => {
    const initial = { ...view(), sheets: [{ ...inputs, layout: { appearances: { 0: {}, 1: { wrap: false } } },
        cells: [{ address: 'A1', value: 'old', formula: null, rawType: 'string', readOnly: false, appearanceId: 1 }] }] };
    const editor = await open(t, initial);
    editor.edit('new');
    editor.save();
    await setImmediate();
    const saved = structuredClone(initial);
    saved.version = 'v2';
    saved.sheets[0].cells[0].value = 'new';
    saved.sheets[0].layout.appearances[1].wrap = true;
    editor.requests[0].respond(saved);
    await setImmediate();
    assert.equal(editor.cell('A1'), 'new');
    assert.ok(editor.element('cell-A1').firstElementChild.classList.contains('wrap'));
});

test('layout or permission changes in a save response use a full grid refresh', async t => {
    for (const change of ['layout', 'permissions']) {
        await t.test(change, async t => {
            const initial = { ...view(), sheets: [inputs] };
            const editor = await open(t, initial);
            const cell = editor.element('cell-A1');
            editor.edit('5');
            editor.save();
            await setImmediate();
            const saved = structuredClone(initial);
            saved.version = 'v2';
            saved.sheets[0].cells = [{ address: 'A1', value: '5', formula: null, rawType: 'number', readOnly: false }];
            if (change === 'layout') saved.sheets[0].layout = { rowHeights: { 1: 45 } };
            else saved.canEdit = saved.canWrite = false;
            editor.requests[0].respond(saved);
            await setImmediate();
            const current = editor.element('cell-A1');
            assertNotSameNode(current, cell);
            if (change === 'layout') assert.equal(current.style.height, '60px');
            else {
                assert.equal(editor.element('grid').getAttribute('aria-readonly'), 'true');
                assert.equal(current.getAttribute('aria-readonly'), 'true');
                assert.equal(editor.value.readOnly, true);
            }
        });
    }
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

    editor.select('B1');
    editor.edit('1');
    assert.equal(editor.cell('A1'), '4');
    editor.select('A1');
    editor.edit('=3+3');
    assert.equal(editor.cell('A1'), '=3+3');
    assert.equal(editor.element('cell-A1').classList.contains('updating-result'), false);
    assert.match(editor.formulaResult(), /result pending/);
});

test('a chart alone triggers preview and network failure leaves stale charts visible', async t => {
    const initial = view();
    initial.sheets[1].cells = [];
    const editor = await open(t, initial);
    editor.edit('5');
    editor.tab('Results');
    assert.match(editor.chartLabel(), /Update pending/i);
    assert.match(editor.calculationHint(), /preview pending/);
    await editor.advance();
    editor.requests[0].reject(new Error('Network failed'));
    await setImmediate();
    assert.match(editor.chartLabel(), /Update pending/i);
    assert.match(editor.calculationHint(), /preview failed/);
    assert.equal(editor.element('notice').hidden, true);
});

test('a preview conflict or wrong version leaves previews stale and manual save available', async t => {
    const editor = await open(t);
    editor.edit('5');
    editor.tab('Results');
    assert.equal(editor.cell('A1'), '1.00');
    await editor.advance();
    editor.requests[0].respond(preview('5', 'wrong-version'));
    await setImmediate();
    assert.equal(editor.cell('A1'), '=Inputs!A1');
    assert.match(editor.formulaResult(), /preview is stale/);
    editor.tab('Inputs');
    editor.edit('12');
    editor.tab('Results');
    assert.equal(editor.cell('A1'), '=Inputs!A1');
    await editor.advance();
    editor.requests[1].respond({ error: 'Conflict' }, { status: 409 });
    await setImmediate();
    assert.equal(editor.cell('A1'), '=Inputs!A1');
    assert.match(editor.formulaResult(), /preview failed/);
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
    assert.equal(editor.formulaResult(), '');
    assert.equal(editor.element('save-status').textContent, 'Saved');
});

test('a completed preview stays visible during autosave and clears on conflict', async t => {
    const editor = await open(t);
    editor.edit('5');
    editor.tab('Results');
    await editor.advance();
    editor.requests[0].respond(preview('5'));
    await setImmediate();
    assert.equal(editor.cell('A1'), '5.00');
    const charts = editor.element('workbook-charts');
    const chart = charts.querySelector('svg');
    assert.ok(chart);
    await editor.advance(1299);
    assert.equal(editor.requests.length, 1);
    await editor.advance(1);
    const save = editor.requests[1];
    assert.equal(save.path, api + query);
    assert.equal(editor.cell('A1'), '5.00');
    assertSameNode(charts.querySelector('svg'), chart);
    save.respond({ error: 'Conflict' }, { status: 409 });
    await editor.advance();
    assert.equal(editor.cell('A1'), '=Inputs!A1');
    assert.match(editor.formulaResult(), /preview is stale/);
    assert.equal(editor.requests.length, 2);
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
    assertSameNode(editor.element('cell-A1'), cell);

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
        { address: 'B3', value: '9000', formula: null, rawType: 'string', readOnly: false },
        { address: 'B4', value: '25', formula: null, rawType: 'number', readOnly: false }];
    const editor = await open(t, { ...view(), sheets: [{ ...inputs, cells, layout: { conditionalFormats } }] });
    const statusCell = editor.element('cell-A1');
    const second = editor.element('cell-B2');
    const length = () => second.style.getPropertyValue('--data-bar-width');
    const literalLength = () => editor.element('cell-B4').style.getPropertyValue('--data-bar-width');
    assertNoNode(editor.element('cell-B20'));
    assert.equal(editor.element('cell-B3').classList.contains('has-data-bar'), false);
    assert.equal(statusCell.style.getPropertyValue('--conditional-fill'), '#D9EDE1');
    assert.equal(length(), '50%');
    assert.equal(literalLength(), '70%');

    editor.select('D1');
    editor.edit('change');
    assert.equal(statusCell.style.getPropertyValue('--conditional-fill'), '#D9EDE1');
    assert.equal(length(), '50%');
    assert.equal(literalLength(), '90%');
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
    assert.equal(literalLength(), '40%');
    assert.equal(second.style.getPropertyValue('--data-bar-color'), '#9BD2C1');
    assertSameNode(editor.element('cell-B2'), second);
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
    assertNoNode(editor.element('cell-A20'));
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
    assertSameNode(editor.element('cell-B1'), second);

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
