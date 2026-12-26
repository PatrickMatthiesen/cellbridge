import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'editor-commands.js', 'workbook-client.js',
    'workbook-charts.js', 'editor-session.js', 'workbook.js',
].map(readAsset));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const sheetName = 'Sales figures';
const rectangle = { startRow: 2, startColumn: 2, endRow: 4, endColumn: 3 };
const cells = value => [{ address: 'A1', value, formula: null, rawType: 'string', readOnly: false }];

async function openWorkbook(t, initial, ...responses) {
    const url = '/api/workbooks/' + id;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    closeAfterTest(t, window);
    const { document, Event, KeyboardEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} disconnect() {} };
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.Element.prototype.getClientRects = function () {
        if (!this.isConnected || this.closest('[hidden], [inert]')) return [];
        return [new window.DOMRect(0, 0, 32, 32)];
    };

    const dialog = element('structure-dialog');
    const requests = [];
    window.fetch = async (_, { body }) => {
        requests.push({ body: body && JSON.parse(body) });
        const reply = requests.length === 1 ? initial : responses[requests.length - 2];
        assert.ok(reply, 'Unexpected workbook request');
        return typeof reply === 'function' ? reply() : Response.json(reply);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.ok(element('address').value, element('notice-text').textContent);
    function input(field, value) {
        field.value = value;
        field.dispatchEvent(new Event('input', { bubbles: true }));
    }
    function key(key, modifiers = {}, target = grid) {
        target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers }));
    }
    return {
        window, element, document, dialog, grid, requests, input, key,
        select(range) {
            const box = element('address');
            box.focus();
            box.value = range;
            key('Enter', {}, box);
        },
        openDropdown() {
            element('editor-tab-data').click();
            element('dropdown').click();
            assert.ok(dialog.open);
        },
        edit(value) {
            element('value').focus();
            input(element('value'), value);
        },
        submit() { element('structure-form').requestSubmit(element('structure-apply')); },
    };
}

function warnsBeforeUnload({ window }) {
    const event = new window.Event('beforeunload', { cancelable: true });
    window.dispatchEvent(event);
    return event.defaultPrevented;
}

function rangeView(revision, namedRanges, choices) {
    const data = {
        name: 'Planning', canWrite: true, canEdit: true, version: 'v' + revision, csrfToken: 'token',
        sheets: [
            { name: sheetName, readOnly: false, cells: cells('Original'), readOnlyRanges: [], layout: { canEditDropdowns: true, namedRanges } },
            { name: 'Another sheet', readOnly: false, cells: [], readOnlyRanges: [], layout: { namedRanges: { Regional_Sales: 'E3:F6' } } },
        ],
    };
    if (choices) data.sheets[0].layout.validations = [{
        ranges: [rectangle], literalList: true, allowBlank: true, choices,
    }];
    if (revision > 1) data.history = 'h' + revision;
    return data;
}

function searchWorkbookTools(workbook, query) {
    const { document, element } = workbook;
    workbook.key('q', { altKey: true });
    const search = document.querySelector('.editor-command-input');
    assertSameNode(document.activeElement, search);
    workbook.input(search, query);
    assert.equal(element('editor-command-results').querySelectorAll('[role="option"]').length, 1);
    workbook.key('Enter', {}, search);
    assert.ok(workbook.dialog.hasAttribute('data-editor-panel'));
}

test('the first named range requires an explicit command and saves pending cell values first', async t => {
    const data = rangeView(1);
    delete data.sheets[1].layout;
    const saved = structuredClone(data);
    saved.sheets[0].cells = cells('Updated');
    saved.version = 'v2';
    const workbook = await openWorkbook(t, data, saved, rangeView(3, { Total: 'A1' }));
    const { element, requests } = workbook;
    workbook.select('Total');
    assert.equal(element('address').getAttribute('aria-invalid'), 'true');
    workbook.key('Escape', {}, element('address'));
    assert.equal(requests.length, 1);
    workbook.edit('Updated');
    element('named-ranges').click();
    workbook.input(element('range-name'), 'Total');
    workbook.submit();
    await setImmediate();
    assert.equal(requests[1].body.changes[0].value, 'Updated');
    assert.deepEqual(requests[2].body, { version: 'v2', edit: { kind: 'defineName', sheet: sheetName, range: 'A1', name: 'Total' } });
});

test('named ranges use the selected rectangle, prevent replacement and remove only the chosen exact match', async t => {
    const names = { Budget: 'B2:C4', Forecast: 'B2:C4' };
    const remaining = { Forecast: 'B2:C4' };
    function view(revision, names, result) {
        const data = rangeView(revision, names);
        const sheet = data.sheets[0];
        sheet.layout.autoFilter = { startRow: 1, startColumn: 1, endRow: 4, endColumn: 2 };
        sheet.cells.push(...['Red', 'Blue', 'Red'].map((value, row) => ({
            ...cells(value)[0], address: 'B' + (row + 2)
        })), { address: 'A2', value: result, formula: '=IFERROR(ROWS(Budget),0)', rawType: 'formula',
            resultType: 'number', calculated: true, readOnly: false });
        return data;
    }
    const workbook = await openWorkbook(t, view(1, remaining, '0'), view(2, names, '3'),
        view(3, remaining, '0'), view(4, names, '3'), view(5, remaining, '0'), view(6, names, '3'));
    const { element, document, requests, grid } = workbook;
    workbook.select('C4:B2');
    searchWorkbookTools(workbook, 'named ranges');
    assertSameNode(document.activeElement, element('range-name'));
    for (const invalid of ['regional_sales', 'FORECAST', 'A1', 'XFD1048576', 'R1C', 'True', '2days', 'A B', 'A'.repeat(256)]) {
        workbook.input(element('range-name'), invalid);
        assert.equal(element('range-name').getAttribute('aria-invalid'), 'true', invalid);
        assert.equal(element('structure-apply').disabled, true);
    }
    workbook.input(element('range-name'), 'Budget');
    assert.equal(warnsBeforeUnload(workbook), true);
    assert.ok([...element('named-range-list').querySelectorAll('button')].every(button => button.disabled));
    workbook.select('D5');
    workbook.submit();
    assert.equal(element('structure-apply').disabled, true);
    assert.match(element('structure-review').textContent, /B2:C4/);
    workbook.select('B2:C4');
    const cell = element('cell-A1');
    workbook.submit();
    await setImmediate();
    assert.strictEqual(element('cell-A1'), cell);
    assert.deepEqual(requests[1].body.edit, { kind: 'defineName', sheet: sheetName, range: 'B2:C4', name: 'Budget' });
    workbook.select('B3');
    element('named-ranges').click();
    assertNoNode(document.querySelector('[data-remove-name]'));
    element('structure-cancel').click();
    workbook.select('budget');
    assert.equal(element('address').value, 'B2:C4');
    element('named-ranges').click();
    document.querySelector('[data-remove-name="Budget"]').click();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'removeName', sheet: sheetName, range: 'B2:C4', name: 'Budget' });
    element('cell-B1').querySelector('.filter-arrow').click();
    workbook.input(element('filter-search'), 'Red');
    element('filter-apply').click();
    workbook.select('B4');
    const filteredCell = element('cell-A1');
    const formula = element('cell-A2');
    assert.equal(formula.textContent, '0');
    Object.assign(grid, { scrollLeft: 20, scrollTop: 24 });
    element('undo').click();
    element('redo').click();
    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[3].body, { version: 'v3', history: 'h3', restore: 'h3' });
    assert.deepEqual(requests[5].body, { version: 'v5', history: 'h5', restore: 'h5' });
    assert.strictEqual(element('cell-A1'), filteredCell);
    assert.strictEqual(element('cell-A2'), formula);
    assert.equal(formula.textContent, '3');
    assertNoNode(element('cell-B3'));
    assert.deepEqual([grid.scrollLeft, grid.scrollTop, element('address').value], [20, 24, 'B2:C4']);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-B2');
    workbook.select('A1');
    workbook.select('budget');
    assert.equal(element('address').value, 'B2:C4');
});

test('named ranges preserve merged corners and surface rejected removals without changing the list', async t => {
    const data = rangeView(1, { Summary: 'A1:C4' });
    data.sheets[0].layout.merges = [rectangle];
    const workbook = await openWorkbook(t, data,
        () => Response.json({ error: 'Used in a formula.' }, { status: 422 }));
    const { element, document } = workbook;
    workbook.select('Summary');
    assert.equal(element('address').value, 'A1:C4');
    element('named-ranges').click();
    document.querySelector('[data-remove-name="Summary"]').click();
    await setImmediate();
    assert.match(element('structure-message').textContent, /Used in a formula/);
    assert.equal(element('range-name').disabled, false);
    element('structure-cancel').click();
    workbook.select('D1');
    workbook.select('Summary');
    assert.equal(element('address').value, 'A1:C4');
});

test('read-only workbooks can navigate names by keyboard and across tabs without authoring controls', async t => {
    const data = rangeView(1, { Home: 'A1' });
    data.canWrite = data.canEdit = false;
    const workbook = await openWorkbook(t, data);
    const { element, document, grid } = workbook;
    element('address').focus();
    workbook.key('ArrowDown', { altKey: true }, element('address'));
    assert.equal(element('range-name').disabled, true);
    assert.equal(element('structure-apply').hidden, true);
    assertNoNode(document.querySelector('[data-remove-name]'));
    const go = [...element('named-range-list').querySelectorAll('button')].find(button => button.textContent.includes('Regional_Sales'));
    go.click();
    assertSameNode(document.activeElement, grid);
    assert.equal(element('sheet-picker').value, 'Another sheet');
    assert.equal(element('address').value, 'E3:F6');
    workbook.select(' HOME ');
    assert.equal(element('sheet-picker').value, sheetName);
    assert.equal(element('address').value, 'A1');
    assert.equal(element('dropdown').disabled, true);
    assert.equal(workbook.requests.length, 1);
});

function scopedView(revision, local = { Budget: 'B2:B4' }, other = { Budget: 'E1:E3' }) {
    const data = rangeView(revision, { Regions: 'C2:C4' });
    data.sheets[0].layout.localNamedRanges = local;
    data.sheets[1].layout.localNamedRanges = other;
    for (const sheet of data.sheets) sheet.layout.canEditValidations = true;
    return data;
}

test('worksheet names navigate independently in the name box, list and command search', async t => {
    const data = scopedView(1, { Budget: 'B2:B4', Targets: 'A4' }, { Budget: 'E1:E3', Rates: 'G5' });
    data.sheets[1].name = "O'Brien! Sales";
    data.canWrite = data.canEdit = false;
    const workbook = await openWorkbook(t, data);
    const { document, element } = workbook;
    workbook.select('budget');
    assert.equal(element('address').value, 'B2:B4');
    workbook.select('Rates');
    assert.equal(element('address').getAttribute('aria-invalid'), 'true');
    workbook.key('Escape', {}, element('address'));
    workbook.select("'O''Brien! Sales'!BUDGET");
    assert.equal(element('sheet-picker').value, data.sheets[1].name);
    assert.equal(element('address').value, 'E1:E3');
    workbook.select('A1');
    workbook.select('Budget');
    assert.equal(element('address').value, 'E1:E3');
    element('named-ranges').click();
    assertNoNode(document.querySelector('[data-edit-name]'));
    assert.equal(element('range-scope').disabled, true);
    const rows = element('named-range-list').querySelectorAll('[data-name-scope="sheet"]');
    assert.equal(rows.length, 4);
    element('named-range-list').querySelector('[data-name-sheet="Sales figures"] button').click();
    assert.equal(element('sheet-picker').value, sheetName);
    assert.equal(element('address').value, 'B2:B4');
    workbook.key('q', { altKey: true });
    const search = document.querySelector('.editor-command-input');
    workbook.input(search, 'Budget');
    const options = [...element('editor-command-results').querySelectorAll('[role="option"]')];
    assert.equal(options.length, 2);
    const other = options.find(option => option.textContent.includes(data.sheets[1].name));
    assert.match(other.textContent, /Worksheet/);
    other.click();
    assert.equal(element('sheet-picker').value, data.sheets[1].name);
    assert.equal(element('address').value, 'E1:E3');
    assert.equal(workbook.requests.length, 1);
});

test('validation limits names and pauses sheet navigation in search and the footer', async t => {
    const workbook = await openWorkbook(t, scopedView(1, { LocalSales: 'D1:D3' }, { LocalRates: 'F1:F2' }));
    const { element } = workbook;
    function sources() {
        element('editor-tab-data').click();
        element('data-validation').click();
        workbook.input(element('validation-type'), 'list');
        assert.ok(element('sheet-picker').disabled);
        assert.ok([...element('sheets').children].every(tab => tab.disabled));
        assert.match(element('sheet-picker').title, /Finish editing in the side pane/);
        const options = [...element('validation-source').options].map(option => option.value);
        const search = workbook.document.querySelector('.editor-command-input');
        workbook.key('q', { altKey: true }, element('validation-type'));
        workbook.input(search, options.includes('LocalSales') ? 'LocalRates' : 'LocalSales');
        const other = element('editor-command-results').querySelector('[role="option"]');
        assert.equal(other.getAttribute('aria-disabled'), 'true');
        assert.match(other.textContent, /Finish editing in the side pane/);
        workbook.key('Escape', {}, search);
        element('inspector-cancel').click();
        return options;
    }
    assert.deepEqual(sources(), ['', 'Regions', 'LocalSales']);
    await Promise.resolve();
    assert.equal(element('worksheet-inspector').hidden, true);
    assert.equal(element('sheet-picker').disabled, false);
    assert.ok([...element('sheets').children].every(tab => !tab.disabled));
    workbook.select('Regional_Sales');
    assert.deepEqual(sources(), ['', 'Regions', 'LocalRates']);
});

test('creating and removing a worksheet name permits a duplicate only on another worksheet', async t => {
    const workbook = await openWorkbook(t, scopedView(1, { Total: 'D5' }),
        scopedView(2, { Budget: 'A1', Total: 'D5' }), scopedView(3, { Total: 'D5' }));
    const { document, element, requests } = workbook;
    element('named-ranges').click();
    workbook.input(element('range-name'), 'Budget');
    assert.equal(element('structure-apply').disabled, true);
    workbook.input(element('range-scope'), 'sheet');
    assert.equal(element('structure-apply').disabled, false);
    for (const name of ['TOTAL', 'regions', 'Regional_Sales']) {
        workbook.input(element('range-name'), name);
        assert.equal(element('structure-apply').disabled, true, name);
    }
    workbook.input(element('range-name'), 'Budget');
    workbook.key('Enter', {}, element('range-name'));
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'defineName', sheet: sheetName, name: 'Budget', range: 'A1', type: 'sheet' });
    element('named-ranges').click();
    assert.equal(element('range-scope').value, 'workbook');
    document.querySelector('[data-remove-name="Budget"]').click();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'removeName', sheet: sheetName, name: 'Budget', range: 'A1', type: 'sheet' });
    workbook.select('Another sheet!Budget');
    assert.equal(element('address').value, 'E1:E3');
});

test('editing a name with a hidden column can retarget it without changing the name', async t => {
    const data = scopedView(1);
    data.sheets[0].layout.columnWidths = { 2: 0 };
    const workbook = await openWorkbook(t, data, scopedView(2, { Budget: 'G5' }));
    workbook.element('named-ranges').click();
    workbook.document.querySelector('[data-name-sheet="Sales figures"] [data-edit-name="Budget"]').click();
    assert.equal(workbook.element('range-address').value, 'B2:B4');
    workbook.input(workbook.element('range-address'), 'G5');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'editName', type: 'sheet', sheet: sheetName,
        name: 'Budget', previousName: 'Budget', range: 'G5', previousRange: 'B2:B4' });
});

test('editing a name on another worksheet preserves scope and retries a rejected retarget without losing the draft', async t => {
    const workbook = await openWorkbook(t, scopedView(1),
        () => Response.json({ error: 'Open this workbook in Excel to change a name used by formulas.' }, { status: 422 }),
        scopedView(2, undefined, { Revenue: 'F2:G5' }));
    const { document, element, requests, dialog } = workbook;
    element('named-ranges').click();
    document.querySelector('[data-name-sheet="Another sheet"] [data-edit-name="Budget"]').click();
    assert.ok(dialog.hasAttribute('data-editor-panel'));
    assert.equal(element('sheet-picker').value, 'Another sheet');
    assert.equal(element('address').value, 'E1:E3');
    const name = element('range-name');
    const range = element('range-address');
    assertSameNode(document.activeElement, name);
    assert.equal(name.value.slice(name.selectionStart, name.selectionEnd), 'Budget');
    assert.equal(element('range-scope').disabled, true);
    assert.equal(element('range-scope').value, 'sheet');
    assert.equal(range.value, 'E1:E3');
    assert.equal(element('structure-apply').disabled, true);
    assert.equal(warnsBeforeUnload(workbook), false);
    for (const invalid of ['', 'D', 'XFD1', 'A10001', 'B1:A3', 'Sheet1!A1', 'A1:A2:A3']) {
        workbook.input(range, invalid);
        assert.equal(range.getAttribute('aria-invalid'), 'true', invalid);
        assert.equal(element('structure-apply').disabled, true);
    }
    workbook.input(range, '$f$2:g5');
    assert.equal(element('structure-apply').disabled, false);
    assert.equal(warnsBeforeUnload(workbook), true);
    workbook.key('Enter', { isComposing: true }, range);
    assert.equal(range.disabled, false);
    workbook.key('Enter', {}, range);
    assert.equal(range.disabled, true);
    workbook.key('Escape', {}, range);
    assert.ok(dialog.open);
    await setImmediate();
    const edit = { kind: 'editName', type: 'sheet', sheet: 'Another sheet', name: 'Budget', previousName: 'Budget',
        range: 'F2:G5', previousRange: 'E1:E3' };
    assert.deepEqual(requests[1].body.edit, edit);
    assert.match(element('structure-message').textContent, /Open this workbook in Excel/);
    assert.equal(range.value, '$f$2:g5');
    assert.equal(range.disabled, false);
    workbook.input(name, 'regions');
    assert.equal(element('structure-apply').disabled, true);
    workbook.input(name, 'Revenue');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { ...edit, name: 'Revenue' });
    assert.equal(dialog.open, false);
    workbook.select('Revenue');
    assert.equal(element('address').value, 'F2:G5');
    workbook.select('Sales figures!Budget');
    assert.equal(element('address').value, 'B2:B4');
});

test('workbook rename omits scope, checks other worksheet names and protects a moved selection', async t => {
    const saved = scopedView(2);
    saved.sheets[0].layout.namedRanges = { Areas: 'C2:C4' };
    const workbook = await openWorkbook(t, scopedView(1, {}), saved);
    const { document, element, requests } = workbook;
    function editRegions() {
        element('named-ranges').click();
        document.querySelector('[data-edit-name="Regions"]').click();
    }
    editRegions();
    assert.equal(element('range-scope').value, 'workbook');
    workbook.input(element('range-name'), 'budget');
    assert.equal(element('structure-apply').disabled, true);
    workbook.key('Escape', {}, element('range-name'));
    assert.equal(workbook.dialog.open, false);
    assert.equal(warnsBeforeUnload(workbook), false);
    editRegions();
    workbook.input(element('range-name'), 'Areas');
    workbook.select('D5');
    workbook.submit();
    assert.equal(element('structure-apply').disabled, true);
    assert.match(element('structure-review').textContent, /C2:C4/);
    workbook.select('C2:C4');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'editName', sheet: sheetName, name: 'Areas', previousName: 'Regions',
        range: 'C2:C4', previousRange: 'C2:C4' });
});

test('a pending cell save that replaces a worksheet name with a workbook name blocks the stale edit', async t => {
    const saved = scopedView(2, {}, {});
    saved.sheets[0].cells = cells('Updated');
    saved.sheets[0].layout.namedRanges.Budget = 'B2:B4';
    const workbook = await openWorkbook(t, scopedView(1), saved);
    workbook.edit('Updated');
    workbook.element('named-ranges').click();
    workbook.document.querySelector('[data-name-sheet="Sales figures"] [data-edit-name="Budget"]').click();
    workbook.input(workbook.element('range-name'), 'Proposed');
    workbook.submit();
    await setImmediate();
    assert.equal(workbook.requests.length, 2);
    assert.equal(workbook.requests[1].body.changes[0].value, 'Updated');
    assert.match(workbook.element('structure-message').textContent, /range changed/);
    assert.equal(workbook.element('range-name').value, 'Proposed');
    assert.equal(workbook.element('structure-apply').disabled, true);
    assert.equal(warnsBeforeUnload(workbook), true);
});

test('dropdown authoring keeps literal options and edits or removes the whole rule from one cell', async t => {
    const choices = [' Pending ', 'A"B', 'Done'];
    const workbook = await openWorkbook(t, rangeView(1), rangeView(2, null, choices),
        rangeView(3, null, ['New', 'Done']), rangeView(4), rangeView(5, null, ['New', 'Done']), rangeView(6));
    const { document, requests, element } = workbook;
    workbook.select('B2:C4');
    searchWorkbookTools(workbook, 'dropdown');
    assertSameNode(document.activeElement, element('dropdown-options'));
    assert.equal(element('remove-dropdown').hidden, true);
    for (const invalid of ['One,Two', 'One\n\nTwo', 'One\n ', 'One\n', 'One\tTwo', 'A'.repeat(253) + '\n"']) {
        workbook.input(element('dropdown-options'), invalid);
        assert.equal(element('structure-apply').disabled, true, invalid);
        assert.equal(element('dropdown-options').getAttribute('aria-invalid'), 'true');
    }
    workbook.input(element('dropdown-options'), 'A'.repeat(252) + '\n"');
    assert.equal(element('structure-apply').disabled, false);
    workbook.input(element('dropdown-options'), choices.join('\n'));
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'setDropdown', sheet: sheetName, range: 'B2:C4', name: choices.join('\n') });
    workbook.select('C3');
    workbook.openDropdown();
    assert.match(element('structure-selection').textContent, /B2:C4/);
    assert.equal(element('dropdown-options').value, choices.join('\n'));
    assert.equal(element('structure-apply').disabled, true);
    assert.equal(warnsBeforeUnload(workbook), false);
    workbook.input(element('dropdown-options'), 'New\nDone');
    assert.equal(element('remove-dropdown').disabled, true);
    workbook.select('B4');
    workbook.submit();
    assert.equal(element('structure-apply').disabled, true);
    workbook.select('C3');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'setDropdown', sheet: sheetName, range: 'B2:C4', name: 'New\nDone' });
    workbook.openDropdown();
    element('remove-dropdown').click();
    await setImmediate();
    assert.deepEqual(requests[3].body.edit, { kind: 'removeDropdown', sheet: sheetName, range: 'B2:C4' });
    element('undo').click();
    await setImmediate();
    workbook.openDropdown();
    assert.equal(element('dropdown-options').value, 'New\nDone');
    element('structure-cancel').click();
    element('redo').click();
    await setImmediate();
    assert.deepEqual(requests[5].body, { version: 'v5', history: 'h5', restore: 'h5' });
    workbook.openDropdown();
    assert.equal(element('dropdown-options').value, '');
});

test('dropdown authoring blocks unsupported rules and partial overlaps while keeping other ranges available', async t => {
    const data = rangeView(1, null, ['Low', 'High']);
    const column = startColumn => ({ ...rectangle, startColumn, endColumn: startColumn });
    data.sheets[0].cells[0].readOnly = true;
    data.sheets[0].readOnlyRanges.push(column(10));
    data.sheets[0].layout.validations.push(
        { ranges: [column(4)], minimum: 0, maximum: 10, allowBlank: true },
        { ranges: [column(5)], choices: ['External'], allowBlank: true },
        { ranges: [column(6), column(7)], literalList: true, choices: ['Multiple'], allowBlank: true });
    const workbook = await openWorkbook(t, data);
    for (const range of ['A1', 'B1:C3', 'B2:B4', 'B2:C5', 'D2', 'E3', 'F3', 'G2:G4', 'H1:I5001', 'J1:J3']) {
        workbook.select(range);
        assert.equal(workbook.element('dropdown').disabled, true, range);
    }
    for (const range of ['B2:C4', 'C4', 'H1:I5000']) {
        workbook.select(range);
        assert.equal(workbook.element('dropdown').disabled, false, range);
    }
    workbook.select('Regional_Sales');
    assert.equal(workbook.element('dropdown').disabled, true);
    assert.equal(workbook.requests.length, 1);
});

test('a cell save that changes the dropdown leaves the stale draft visible without overwriting the new rule', async t => {
    const saved = rangeView(2, null, ['Peer']);
    saved.sheets[0].cells = cells('Updated');
    const workbook = await openWorkbook(t, rangeView(1), saved);
    workbook.edit('Updated');
    workbook.select('B2:C4');
    workbook.openDropdown();
    workbook.input(workbook.element('dropdown-options'), 'Local');
    workbook.submit();
    await setImmediate();
    assert.equal(workbook.requests.length, 2);
    assert.equal(workbook.requests[1].body.edit, undefined);
    assert.match(workbook.element('structure-message').textContent, /range changed/);
    assert.equal(workbook.element('dropdown-options').value, 'Local');
    assert.equal(workbook.element('structure-apply').disabled, true);
});
