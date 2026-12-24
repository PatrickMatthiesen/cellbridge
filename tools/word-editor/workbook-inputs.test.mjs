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
const rectangle = (startRow, startColumn, endRow = startRow, endColumn = startColumn) =>
    ({ startRow, startColumn, endRow, endColumn });
const numericInputs = (...ranges) => ({ ranges, allowBlank: true, minimum: 0, maximum: 3 });
const inputSheet = (validations, { cells = [], readOnlyRanges = [], ...layout } = {}) => ({
    name: 'Inputs', readOnly: false, cells, readOnlyRanges, layout: { ...layout, validations },
});

const ordinarySheet = { name: 'Ordinary', readOnly: false, cells: [], readOnlyRanges: [] };

async function openWorkbook(t, worksheet, canEdit = true, otherSheets = [ordinarySheet]) {
    const url = '/api/workbooks/' + id;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
    const { document, KeyboardEvent, InputEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    const name = element('address');
    const choices = element('cell-choices');
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, { clientWidth: { value: 390 }, clientHeight: { value: 240 } });
    Object.defineProperties(choices, { offsetWidth: { value: 28 }, offsetHeight: { value: 28 } });
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    window.TextEncoder = TextEncoder;
    const observers = new Map();
    window.ResizeObserver = class {
        constructor(callback) { this.callback = callback; }
        observe(target) { observers.set(target, this.callback); }
    };
    window.fetch = async (_, { method }) => {
        assert.equal(method, 'GET');
        return Response.json({
            name: 'Calculator', canWrite: canEdit, canEdit, version: 'v1', csrfToken: 'token',
            sheets: [worksheet, ...otherSheets],
        });
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(grid.hidden, false, element('notice-text').textContent);

    const key = (key, options = {}, target = grid) => target.dispatchEvent(new KeyboardEvent('keydown', {
        key, bubbles: true, cancelable: true, ...options,
    }));
    return {
        window, element, grid, key, choices,
        selected: () => name.value,
        resize(target) { observers.get(target)?.(); },
        select(address) {
            name.focus();
            name.value = address;
            key('Enter', {}, name);
        },
        type(target, value) {
            target.value = value;
            target.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
        },
        async scroll(left, top) {
            grid.scrollLeft = left;
            grid.scrollTop = top;
            grid.dispatchEvent(new window.Event('scroll'));
            await new Promise(resolve => window.requestAnimationFrame(resolve));
        },
    };
}

test('ordinary cells stay editable beside validation rules while the input keeps its own restrictions', async t => {
    const sheet = inputSheet([numericInputs(rectangle(1, 2))]);
    const { element, key, select, type, window } = await openWorkbook(t, sheet);
    const command = kind => window.document.querySelector('[data-structure-command="' + kind + '"]');
    assert.equal(element('input-navigation').hidden, false);
    assert.equal(element('input-count').textContent, '1 editable input');
    assert.equal(element('bold').disabled, false);
    element('bold').click();
    assert.equal(element('cell-A1').style.fontWeight, 'bold');
    assert.equal(command('insertRow').disabled, false);
    assert.equal(command('rowHeight').disabled, false);
    assert.equal(command('createTable').disabled, false);
    select('A1:B1');
    assert.equal(command('createTable').disabled, true);
    assert.equal(element('bold').disabled, true);
    select('B1');
    assert.equal(element('value').readOnly, false);
    assert.equal(element('bold').disabled, true);
    assert.equal(element('auto-sum').disabled, true);
    assert.equal(element('cell-B1').classList.contains('validated-input'), true);
    element('value').focus();
    type(element('value'), '7');
    key('Enter', {}, element('value'));
    assert.equal(element('address').value, 'B1');
    assert.equal(element('cell-B1').textContent, '');
    type(element('value'), '3');
    key('Enter', {}, element('value'));
    assert.equal(element('cell-B1').textContent, '3');
    assert.equal(element('bold').disabled, false);
});

test('validation leaves ordinary formulas and merge anchors editable and respects cell and range locks', async t => {
    const sheet = inputSheet([numericInputs(rectangle(2, 1))], {
        cells: [
            { address: 'A1', value: 'Title', rawType: 'string', formula: null, readOnly: false },
            { address: 'C1', value: '2', rawType: 'formula', formula: '=1+1', calculated: true, resultType: 'number', readOnly: false },
            { address: 'D1', value: 'Locked', rawType: 'string', formula: null, readOnly: true },
        ],
        merges: [rectangle(1, 1, 1, 2)],
        readOnlyRanges: [rectangle(1, 2), rectangle(1, 5)],
    });
    const { element, key, select, type } = await openWorkbook(t, sheet);
    const value = element('value');
    for (const [address, entry] of [['A1', 'Updated'], ['C1', '=2+2']]) {
        select(address);
        assert.equal(value.readOnly, false);
        assert.equal(element('bold').disabled, false);
        value.focus();
        type(value, entry);
        key('Enter', {}, value);
        select(address);
        assert.equal(value.value, entry);
    }
    for (const address of ['D1', 'E1']) {
        select(address);
        assert.equal(value.readOnly, true);
        assert.equal(element('bold').disabled, true);
    }
    element('next-input').click();
    assert.equal(element('address').value, 'A2');
});

test('All sheets uses the tab switch guards and keeps the selected tab in view', async t => {
    const { element, grid, key, selected, type, select, resize, window } = await openWorkbook(t, inputSheet([
        numericInputs(rectangle(1, 2)),
    ]));
    const picker = element('sheet-picker');
    const tabs = element('sheets');
    const [inputs, ordinary] = tabs.children;
    let stripWidth = 160;
    tabs.getBoundingClientRect = () => ({ left: 0, right: stripWidth });
    ordinary.getBoundingClientRect = () => ({ left: 80 - tabs.scrollLeft, right: 160 - tabs.scrollLeft });
    inputs.getBoundingClientRect = () => ({ left: -tabs.scrollLeft, right: 80 - tabs.scrollLeft });
    function choose(name) {
        picker.focus();
        picker.value = name;
        picker.dispatchEvent(new window.Event('change', { bubbles: true }));
    }

    assert.equal(picker.parentElement.hidden, false);
    assert.equal(picker.labels[0].querySelector('span').textContent, 'All sheets');
    assert.deepEqual([...picker.options].map(option => option.value), ['Inputs', 'Ordinary']);
    assert.equal(picker.value, 'Inputs');
    assert.equal(element('range-help').textContent, 'Grid range A1:DX10000.');
    assert.match(grid.getAttribute('aria-describedby'), /range-help/);
    assert.match(element('worksheet-help').textContent, /The grid covers A1:DX10000/);
    assert.equal(element('formatting').hidden, false);
    assert.equal(element('bold').disabled, false);
    assert.equal(element('auto-sum').hidden, false);
    assert.equal(element('auto-sum').disabled, false);
    assert.equal(element('structure').disabled, false);
    assert.equal(element('extend').disabled, false);
    assert.equal(element('input-navigation').hidden, false);
    assert.equal(element('input-restriction').textContent, 'Validated inputs accept values only.');
    assert.match(element('input-restriction').closest('.workbook').querySelector('.editor-toolbar')
        .getAttribute('aria-describedby'), /input-restriction/);

    select('B1');
    key('F2');
    const editor = element('cell-editor');
    type(editor, '9');
    choose('Ordinary');
    assert.equal(picker.value, 'Inputs');
    assert.equal(inputs.getAttribute('aria-pressed'), 'true');
    assert.equal(selected(), 'B1');
    assert.equal(editor.hidden, false);
    assert.equal(editor.value, '9');
    assert.match(element('notice-text').textContent, /B1: Enter a whole number between 0 and 3/);

    element('sort-dialog').open = true;
    choose('Ordinary');
    assert.equal(picker.value, 'Inputs');
    assert.equal(editor.hidden, false);
    element('sort-dialog').open = false;
    editor.focus();
    type(editor, '2');
    choose('Ordinary');
    assert.equal(editor.hidden, true);
    assert.equal(ordinary.getAttribute('aria-pressed'), 'true');
    assert.equal(picker.value, 'Ordinary');
    assert.equal(selected(), 'A1');
    assert.equal(window.document.activeElement, picker);
    assert.equal(element('formatting').hidden, false);
    assert.equal(element('bold').disabled, false);
    assert.equal(element('auto-sum').hidden, false);
    assert.equal(element('auto-sum').disabled, false);
    assert.equal(element('structure').disabled, false);
    assert.equal(element('workbook-tool-help').hidden, true);
    assert.equal(element('input-navigation').hidden, true);

    stripWidth = 88;
    resize(tabs);
    assert.equal(tabs.scrollLeft, 72);
    inputs.click();
    assert.equal(tabs.scrollLeft, 0);
    assert.equal(picker.value, 'Inputs');
    assert.equal(element('cell-B1').textContent, '2');
    choose('Ordinary');
    assert.equal(tabs.scrollLeft, 72);
});

test('All sheets is available in view-only workbooks and hidden for a single sheet', async t => {
    const sheet = inputSheet([numericInputs(rectangle(1, 1))]);
    const view = await openWorkbook(t, sheet, false);
    const picker = view.element('sheet-picker');
    picker.value = 'Ordinary';
    picker.dispatchEvent(new view.window.Event('change', { bubbles: true }));
    assert.equal(view.grid.getAttribute('aria-label'), 'Worksheet Ordinary');
    assert.equal(view.element('value').readOnly, true);
    assert.equal(view.element('extend').disabled, false);
    for (const id of ['bold', 'auto-sum', 'structure']) {
        assert.equal(view.element(id).hidden, false);
        assert.equal(view.element(id).disabled, true);
    }
    assert.equal(view.element('workbook-tool-help').hidden, false);
    view.element('extend').click();
    view.key('ArrowRight', { shiftKey: true });
    assert.equal(view.selected(), 'A1:B1');

    const single = await openWorkbook(t, sheet, true, []);
    assert.equal(single.element('sheet-picker').parentElement.hidden, true);
    assert.equal(single.element('sheets').children.length, 1);
});

test('input controls and Tab wrap in row-major order across eligible cells', async t => {
    const { element, key, selected, grid, window } = await openWorkbook(t, inputSheet([
        numericInputs(rectangle(3, 2), rectangle(1, 8, 1, 10)),
        numericInputs(rectangle(1, 2, 3, 10)),
    ], {
        rowHeights: { 2: 0 }, columnWidths: { 4: 0 },
        merges: [rectangle(1, 2, 1, 3), rectangle(3, 4, 3, 10)],
        readOnlyRanges: [rectangle(1, 3), rectangle(1, 7), rectangle(1, 8), rectangle(3, 3), rectangle(3, 5, 3, 10)],
        cells: [
            { address: 'B1', value: '1', rawType: 'number', formula: null, readOnly: false, format: { fill: '#FFFF00' } },
            { address: 'E1', value: '0', rawType: 'number', formula: null, readOnly: true },
            { address: 'F1', value: '2', rawType: 'formula', formula: '=1+1', calculated: true, readOnly: true },
            { address: 'I1', value: '2', rawType: 'number', formula: null, calculated: true, readOnly: true },
        ],
        internalLinks: [{ address: 'G1', targetSheet: 'Ordinary', targetAddress: 'A1' }],
    }));
    const next = element('next-input');
    const previous = element('previous-input');
    assert.equal(selected(), 'A1');
    assert.equal(element('input-navigation').hidden, false);
    assert.match(element('input-navigation-help').textContent, /Tab or Shift\+Tab/);
    assert.match(grid.getAttribute('aria-describedby'), /input-navigation-help/);
    assert.equal(next.disabled, false);
    assert.equal(previous.disabled, false);
    assert.equal(element('cell-B1').classList.contains('validated-input'), true);
    assert.equal(element('cell-B1').style.getPropertyValue('--cell-fill'), '#FFFF00');
    assert.equal(element('cell-C1'), null);
    assert.equal(element('cell-D3').classList.contains('validated-input'), false);
    assert.equal(element('cell-E1').classList.contains('validated-input'), false);

    next.click();
    assert.equal(selected(), 'B1');
    assert.equal(window.document.activeElement, grid);
    assert.equal(key('Tab'), false);
    assert.equal(selected(), 'J1');
    assert.equal(element('value').readOnly, false);
    assert.equal(element('value').value, '');
    key('Tab');
    assert.equal(selected(), 'B3');
    key('Tab');
    assert.equal(selected(), 'B1');
    key('Tab', { shiftKey: true });
    assert.equal(selected(), 'B3');
    previous.click();
    assert.equal(selected(), 'J1');
    key('ArrowLeft');
    assert.equal(selected(), 'I1');
    assert.equal(element('value').readOnly, true);
    key('Escape');
    assert.equal(key('Tab'), true);
    assert.equal(selected(), 'I1');

    element('sheets').children[1].click();
    assert.equal(element('input-navigation').hidden, true);
    key('Tab');
    assert.equal(selected(), 'B1');
    key('Tab', { shiftKey: true });
    assert.equal(selected(), 'A1');
});

test('input navigation keeps an invalid draft and commits a valid draft before moving', async t => {
    const { element, grid, key, selected, type, window } = await openWorkbook(t, inputSheet([
        numericInputs(rectangle(1, 2), rectangle(3, 4)),
    ]));
    element('next-input').click();
    key('F2');
    const editor = element('cell-editor');
    type(editor, '9');
    assert.equal(key('Tab', {}, editor), false);
    assert.equal(selected(), 'B1');
    assert.equal(editor.hidden, false);
    assert.match(element('notice-text').textContent, /B1: Enter a whole number between 0 and 3/);
    element('next-input').focus();
    element('next-input').click();
    assert.equal(window.document.activeElement, editor);
    assert.equal(selected(), 'B1');
    assert.equal(editor.value, '9');

    type(editor, '2');
    key('Tab', { shiftKey: true }, editor);
    assert.equal(selected(), 'D3');
    assert.equal(element('cell-B1').textContent, '2');
    assert.equal(window.document.activeElement, grid);
    const value = element('value');
    value.focus();
    type(value, '7');
    key('Tab', { shiftKey: true }, value);
    assert.equal(selected(), 'D3');
    assert.equal(value.value, '7');
    key('Escape', {}, value);
    assert.equal(value.value, '');
    assert.equal(key('Tab'), true);
});

test('whole-grid validation skips a locked rectangle and wraps safely at the grid bounds', async t => {
    const { element, key, selected } = await openWorkbook(t, inputSheet([
        numericInputs(rectangle(1, 1, 10000, 128)),
    ], { readOnlyRanges: [rectangle(1, 1, 9999, 128), rectangle(10000, 1, 10000, 126)] }));
    for (let iteration = 0; iteration < 3; iteration++) {
        element('next-input').click();
        assert.equal(selected(), 'DW10000');
        key('Tab');
        assert.equal(selected(), 'DX10000');
    }
    key('Tab', { shiftKey: true });
    assert.equal(selected(), 'DW10000');
    key('Tab', { shiftKey: true });
    assert.equal(selected(), 'DX10000');
});

test('view-only sheets hide navigation and sheets without visible inputs let Tab leave', async t => {
    const validation = numericInputs(rectangle(1, 2, 10000, 2));
    const view = await openWorkbook(t, inputSheet([validation]), false);
    assert.equal(view.element('input-navigation').hidden, true);
    assert.equal(view.element('cell-B1').classList.contains('validated-input'), false);
    view.key('Tab');
    assert.equal(view.selected(), 'B1');

    const hidden = await openWorkbook(t, inputSheet([validation], { columnWidths: { 2: 0 } }));
    assert.equal(hidden.element('input-navigation').hidden, false);
    assert.equal(hidden.element('next-input').disabled, true);
    assert.match(hidden.element('input-navigation-help').textContent, /no visible inputs/);
    assert.equal(hidden.key('Tab'), true);
    assert.equal(hidden.selected(), 'A1');
});

test('the list picker stays within the scrolled grid at both edges and after zooming', async t => {
    const { element, grid, choices, select, scroll, key, window } = await openWorkbook(t, inputSheet([
        { ranges: [rectangle(8, 4)], choices: ['Open', 'Closed'], allowBlank: false },
    ], { defaultColumnWidth: 16 }));
    const cell = () => element('cell-D8');
    const left = () => parseFloat(cell().style.left);
    const right = () => left() + parseFloat(cell().style.width);
    const pickerLeft = () => parseFloat(choices.style.left);
    const pickerTop = () => parseFloat(choices.style.top);
    const assertInside = () => {
        assert.equal(choices.hidden, false);
        assert.equal(choices.style.visibility, '');
        assert.ok(pickerLeft() >= grid.scrollLeft + 46);
        assert.ok(pickerLeft() + choices.offsetWidth <= grid.scrollLeft + grid.clientWidth);
        assert.ok(pickerTop() + choices.offsetHeight <= grid.scrollTop + grid.clientHeight);
    };

    select('D8');
    assert.equal(right(), grid.scrollLeft + grid.clientWidth);
    assert.equal(pickerLeft() + choices.offsetWidth, left());
    assertInside();
    await scroll(right() - 50, grid.scrollTop);
    assert.equal(pickerLeft(), right());
    assertInside();
    element('zoom-in').click();
    assertInside();
    await scroll(right() + 10, grid.scrollTop);
    assert.equal(choices.style.visibility, 'hidden');
    let pickerOpened = false;
    choices.showPicker = () => { pickerOpened = true; };
    assert.equal(key('ArrowDown', { altKey: true }), false);
    assert.equal(pickerOpened, true);
    assert.equal(window.document.activeElement, choices);
    assert.equal(choices.tabIndex, -1);
    assertInside();
});
