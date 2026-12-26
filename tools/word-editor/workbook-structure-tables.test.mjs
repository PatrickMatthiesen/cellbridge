import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, readAsset } from './test-assets.mjs';
import {
    sheetName, tableRange, cells, view, openWorkbook, warnsBeforeUnload, reviewStructure, scores, menuItem,
    workbookCommands, headerView,
} from './workbook-structure.fixture.mjs';

test('context gestures preserve an inline draft and keep native text menus', async t => {
    const workbook = await openWorkbook(t, view());
    const { document, element, window } = workbook;
    workbook.key('F2');
    const editor = element('cell-editor');
    editor.value = 'Draft';
    editor.dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.equal(workbook.context(editor), false);
    assert.equal(workbook.key('F10', { shiftKey: true }, editor), false);
    const cell = element('cell-B2');
    const down = new window.MouseEvent('mousedown', { button: 2, bubbles: true, cancelable: true });
    cell.dispatchEvent(down);
    assert.equal(down.defaultPrevented, true);
    assert.equal(workbook.context(cell), false);
    assertNoNode(document.querySelector('[role="menu"]'));
    assertSameNode(document.activeElement, editor);
    assert.equal(editor.value, 'Draft');
    assert.equal(element('address').value, 'A1');
    assert.equal(workbook.requests.length, 1);
});

test('a worksheet switch dismisses the menu before a captured command can run', async t => {
    const workbook = await openWorkbook(t, view());
    workbook.key('ContextMenu');
    const clear = menuItem(workbook, 'Clear contents');
    workbook.document.querySelector('#sheets button:nth-child(2)').click();
    assertNoNode(workbook.document.querySelector('[role="menu"]'));
    clear.click();
    assert.equal(workbook.element('undo').disabled, true);
    assert.equal(workbook.element('grid').getAttribute('aria-label'), 'Worksheet Another sheet');
    assert.equal(workbook.requests.length, 1);
});

test('context menus are native on a read-only worksheet', async t => {
    const initial = view();
    initial.sheets[0].readOnly = true;
    const workbook = await openWorkbook(t, initial);
    assert.equal(workbook.context(workbook.element('cell-A1')), false);
    assert.equal(workbook.context(workbook.document.querySelector('.row-header button')), false);
    assert.equal(workbook.key('ContextMenu'), false);
    assertNoNode(workbook.document.querySelector('[role="menu"]'));
});

test('hidden validation inputs keep worksheet menus and explain unavailable navigation', async t => {
    const initial = view();
    initial.sheets[0].layout = {
        columnWidths: { 2: 0 },
        validations: [{ ranges: [{ startRow: 1, startColumn: 2, endRow: 1, endColumn: 2 }],
            minimum: 1, maximum: 3, allowBlank: false }],
    };
    const workbook = await openWorkbook(t, initial);
    const commands = workbookCommands(workbook);
    assert.equal(commands.find('Next input').disabled, true);
    assert.match(commands.find('Next input').reason, /no visible inputs/);
    assert.ok(!commands.suggested.includes('next-input'));
    assert.equal(workbook.context(workbook.element('cell-A1')), true);
    menuItem(workbook, 'Clear contents');
    assertNoNode(workbook.document.querySelector('[role="menuitem"][aria-label="Next input"]'));
    workbook.key('Escape', {}, workbook.document.activeElement);
    assertNoNode(workbook.document.querySelector('[role="menu"]'));
});

test('validation outside the grid leaves tools and table commands available', async t => {
    const initial = view();
    initial.sheets[0].layout.validations = [];
    initial.sheets[0].canEditNotes = true;
    const workbook = await openWorkbook(t, initial);
    const { document, element } = workbook;
    const command = kind => document.querySelector('[data-structure-command="' + kind + '"]');
    assert.equal(element('input-navigation').hidden, true);
    assert.equal(element('cell-note').disabled, false);
    assert.equal(element('toggle-gridlines').disabled, false);
    assert.equal(element('bold').disabled, false);
    assert.equal(workbookCommands(workbook).find('Duplicate worksheet').disabled, false);
    assert.equal(workbook.context(element('cell-A1')), true);
    menuItem(workbook, 'Clear contents');
    assertNoNode(document.querySelector('[role="menuitem"][aria-label="Next input"]'));
    workbook.key('Escape', {}, document.activeElement);
    workbook.select('D1:E3');
    for (const kind of ['merge', 'border', 'createTable', 'insertRow', 'deleteColumn', 'rowHeight', 'columnWidth', 'addChart', 'addRule'])
        assert.equal(command(kind).disabled, false, kind);
    workbook.select('B3');
    assert.equal(command('styleTable').disabled, false);
    assert.equal(command('resizeTable').disabled, false);
    element('sheets').children[1].click();
    assert.equal(command('border').disabled, false);
    assert.equal(command('insertRow').disabled, false);
});

test('worksheet tools protect validated ranges without disabling neighboring cells or table headers', async t => {
    const initial = headerView();
    initial.sheets[0].layout.validations = [{
        ranges: [{ startRow: 3, startColumn: 5, endRow: 7, endColumn: 5 }],
        minimum: 1, maximum: 3, allowBlank: true
    }];
    const workbook = await openWorkbook(t, initial);
    const { document, element } = workbook;
    const command = kind => document.querySelector('[data-structure-command="' + kind + '"]');
    workbook.select('B2');
    assert.equal(command('renameTableHeader').disabled, false);
    assert.equal(command('resizeTable').disabled, false);
    workbook.select('D1:E3');
    const commands = workbookCommands(workbook);
    for (const kind of ['merge', 'border', 'createTable']) {
        assert.equal(command(kind).disabled, true, kind);
        assert.match(commands.reason(command(kind)), /validated inputs/, kind);
        assert.ok(!commands.suggested.includes(command(kind)), kind);
    }
    workbook.select('D1:E2');
    for (const kind of ['merge', 'border', 'createTable']) assert.equal(command(kind).disabled, false, kind);
    workbook.clickCommand('createTable');
    const field = element('structureTableRange');
    field.value = 'D1:E3';
    field.dispatchEvent(new workbook.window.Event('input', { bubbles: true }));
    assert.match(element('structureTableRangeError').textContent, /validated inputs/);
    assert.equal(element('structure-apply').disabled, true);
    assert.equal(workbook.requests.length, 1);
});

test('axis commands allow literal validation lists but protect references to cells across sheets', async t => {
    for (const literalList of [true, false]) {
        const initial = view();
        initial.sheets[0].layout.validations = [{
            ranges: [{ startRow: 8, startColumn: 1, endRow: 10, endColumn: 1 }],
            choices: ['East', 'West'], allowBlank: true, literalList,
        }];
        const workbook = await openWorkbook(t, initial);
        workbook.element('sheets').children[1].click();
        const button = workbook.document.querySelector('[data-structure-command="insertRow"]');
        assert.equal(button.disabled, !literalList);
        if (!literalList) assert.match(workbookCommands(workbook).reason(button), /validation list references/);
    }
});

test('rename table selects the current name and validates the draft before a retryable save', async t => {
    const initial = view();
    initial.sheets[1].layout = { tables: [{ ...initial.sheets[0].layout.tables[0], name: 'Orders' }],
        namedRanges: { Budget: 'A1:B2' } };
    const saved = headerView(2);
    saved.sheets[0].layout.tables[0].name = 'MonthlySales';
    const workbook = await openWorkbook(t, initial,
        () => Response.json({ error: 'That name is in use on a hidden sheet.' }, { status: 422 }), saved, headerView(3));
    const { document, element, requests, dialog } = workbook;
    workbook.select('C3');
    workbook.key('F10', { shiftKey: true });
    menuItem(workbook, 'Rename table').click();
    const input = element('structureRenameTableName');
    assertSameNode(document.activeElement, input);
    assert.equal(input.value.slice(input.selectionStart, input.selectionEnd), 'Sales');
    assert.equal(warnsBeforeUnload(workbook), false);
    assert.equal(element('structure-apply').disabled, true);
    for (const name of ['', 'New table', 'R1C1', 'B5', 'TRUE', 'orders', 'budget']) {
        workbook.input('name', name);
        assert.equal(input.getAttribute('aria-invalid'), 'true', name);
        assert.equal(element('structure-apply').disabled, true);
    }
    assert.equal(requests.length, 1);
    workbook.input('name', 'AnnualSales');
    assert.equal(warnsBeforeUnload(workbook), true);
    workbook.submit();
    await setImmediate();
    assert.equal(dialog.open, true);
    assert.equal(input.value, 'AnnualSales');
    assert.match(element('structure-message').textContent, /hidden sheet/);
    workbook.input('name', ' MonthlySales ');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'renameTable', sheet: sheetName, range: 'C3', name: 'MonthlySales' });
    assert.equal(dialog.open, false);
    workbook.open('renameTable');
    assert.equal(input.value, 'MonthlySales');
    element('structure-cancel').click();
    element('undo').click();
    await setImmediate();
    workbook.open('renameTable');
    assert.equal(input.value, 'Sales');
});

test('table actions are searchable and send one cell for a selected table range', async t => {
    const initial = headerView();
    initial.sheets[0].layout.tables[0].calculatedColumns = [3];
    const workbook = await openWorkbook(t, initial, headerView(2));
    const { document, element, window, requests } = workbook;
    window.eval(await readAsset('editor-commands.js'));
    const input = element('editor-command-panel').querySelector('[role="combobox"]');
    const search = text => {
        input.value = text;
        input.dispatchEvent(new window.Event('input', { bubbles: true }));
        return element('editor-command-panel').querySelector('[role="option"]');
    };
    workbook.select('C3');
    workbook.key('q', { altKey: true });
    assertSameNode(document.activeElement, input);
    assert.match(search('replace calculated column').textContent, /Replace calculated column with valuesCalculated column/);
    assert.match(search('banded rows').textContent, /Hide banded rowsTable style/);
    workbook.key('Escape', {}, input);
    workbook.select('B2:C4');
    workbook.key('q', { altKey: true });
    assert.match(search('replace calculated column').textContent, /Select one data cell/);
    assert.match(search('rename table').textContent, /Rename tableProperties/);
    workbook.key('Enter', {}, input);
    assertSameNode(document.activeElement, element('structureRenameTableName'));
    workbook.input('name', 'UpdatedTable');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'renameTable', sheet: sheetName, range: 'B2', name: 'UpdatedTable' });
    assert.equal(element('address').value, 'B2:C4');
});

test('a preliminary save that removes a calculated column stops its conversion', async t => {
    const initial = headerView();
    initial.sheets[0].layout.tables[0].calculatedColumns = [3];
    const changed = headerView(2);
    changed.sheets[0].cells[0].value = 'New';
    const workbook = await openWorkbook(t, initial, changed);
    workbook.edit('New');
    workbook.select('C3');
    workbook.clickCommand('clearTableColumnFormula');
    await setImmediate();
    assert.equal(workbook.requests.length, 2);
    assert.deepEqual(workbook.requests[1].body.changes, [{ sheet: sheetName, address: 'A1', value: 'New' }]);
    assert.match(workbook.element('notice-text').textContent, /table changed/);
});

test('banded rows toggle the saved style directly, including tables with validation', async t => {
    const data = (revision, showRowStripes) => {
        const workbook = headerView(revision);
        const layout = workbook.sheets[0].layout;
        Object.assign(layout.tables[0], { style: 'TableStyleMedium9', showRowStripes, calculatedColumns: [3] });
        layout.validations = [{ ranges: [{ ...tableRange, startRow: 3, endColumn: 2 }],
            minimum: 1, maximum: 3, allowBlank: true }];
        return workbook;
    };
    const workbook = await openWorkbook(t, data(1, true), data(2, false), data(3, true), () => Response.json({}, { status: 409 }));
    const { element, document, requests, dialog } = workbook;
    const command = kind => document.querySelector('[data-structure-command="' + kind + '"]');
    const toggle = command('toggleTableBandedRows');
    const fill = () => element('cell-C3').style.getPropertyValue('--cell-fill');
    workbook.select('C3');
    for (const kind of ['renameTable', 'resizeTable', 'clearTableColumnFormula'])
        assert.equal(command(kind).disabled, true, kind);
    assert.equal(toggle.getAttribute('aria-label'), 'Hide banded rows');
    assert.equal(toggle.getAttribute('aria-pressed'), 'true');
    assert.equal(fill(), '#83CCEB');
    workbook.open('styleTable');
    assert.equal(element('structure-table-style').value, 'TableStyleMedium9');
    element('structure-cancel').click();
    for (const bandedRows of [false, true]) {
        workbook.clickCommand('toggleTableBandedRows');
        assert.equal(dialog.open, false);
        await setImmediate();
        assert.deepEqual(requests.at(-1).body.edit, { kind: 'styleTable', sheet: sheetName, range: 'C3', bandedRows });
        assert.equal(toggle.getAttribute('aria-label'), bandedRows ? 'Hide banded rows' : 'Show banded rows');
        assert.equal(toggle.getAttribute('aria-pressed'), String(bandedRows));
        assert.equal(fill(), bandedRows ? '#83CCEB' : '#C0E6F5');
    }
    workbook.key('ContextMenu');
    menuItem(workbook, 'Hide banded rows').click();
    await setImmediate();
    assert.match(reviewStructure(workbook, document), /C3\nHide banded rows/);
    assert.equal(fill(), '#83CCEB');
});

test('replace calculated column with values requires a projected data column and supports undo', async t => {
    const data = (revision, calculated) => {
        const workbook = headerView(revision);
        if (calculated) workbook.sheets[0].layout.tables[0].calculatedColumns = [3];
        workbook.sheets[0].cells.push({ address: 'C3', value: '12', formula: calculated ? '=[@Price]*2' : null,
            rawType: calculated ? 'formula' : 'number', readOnly: calculated });
        return workbook;
    };
    const workbook = await openWorkbook(t, data(1, true), data(2, false), data(3, true));
    const { document, element, requests, dialog } = workbook;
    const command = document.querySelector('[data-structure-command="clearTableColumnFormula"]');
    for (const selection of ['A1', 'B3', 'C2', 'C3:C4']) {
        workbook.select(selection);
        assert.equal(command.disabled, true, selection);
        assert.match(workbookCommands(workbook).reason(command), /one data cell in a calculated table column/);
    }
    workbook.select('C3');
    assert.ok(workbookCommands(workbook).suggested.includes(command));
    workbook.key('ContextMenu');
    menuItem(workbook, 'Replace calculated column with values').click();
    assert.equal(dialog.open, false);
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'clearTableColumnFormula', sheet: sheetName, range: 'C3' });
    assert.equal(command.disabled, true);
    assert.equal(element('value').value, '12');
    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[2].body, { version: 'v2', history: 'h2', restore: 'h2' });
    assert.equal(command.disabled, false);
    assert.equal(element('value').value, '=[@Price]*2');
});

test('table header menu edits in place and undo restores the native column', async t => {
    const workbook = await openWorkbook(t, headerView(), headerView(2, 'Unit price'), headerView(3));
    const tableButton = workbook.element('editor-tab-table');
    const createTable = workbook.element('table-tools-button');
    const tableTools = workbook.element('table-tools');
    const enabledCommands = () => [...tableTools.querySelectorAll('button:not(:disabled)')]
        .map(button => button.dataset.structureCommand);
    assert.equal(tableButton.hidden, true);
    assert.equal(createTable.disabled, false);
    assert.deepEqual(enabledCommands(), []);
    assert.equal(tableTools.hidden, true);
    workbook.select('B3');
    assert.equal(tableButton.hidden, false);
    assert.equal(createTable.disabled, true);
    const tableCommands = ['renameTable', 'resizeTable', 'styleTable', 'toggleTableBandedRows'];
    assert.deepEqual(enabledCommands(), [...tableCommands, 'toggleTableTotals', 'setTableColumnFormula', 'deleteTable']);
    workbook.select('B2:C4');
    assert.deepEqual(enabledCommands(), [...tableCommands, 'deleteTable']);
    workbook.select('B2');
    assert.equal(workbook.element('value').readOnly, false);
    assert.equal(workbook.element('cell-B2').hasAttribute('aria-readonly'), false);
    assert.deepEqual(enabledCommands(), ['renameTable', 'resizeTable', 'renameTableHeader', 'styleTable', 'toggleTableBandedRows', 'toggleTableTotals', 'deleteTable']);
    tableButton.click();
    assert.equal(tableTools.hidden, false);
    workbook.element('rename-table-header').click();
    assert.equal(workbook.dialog.open, false);
    const editor = workbook.element('cell-editor');
    assertSameNode(workbook.document.activeElement, editor);
    assert.equal(editor.value, 'Price');
    assert.equal(editor.selectionEnd - editor.selectionStart, 5);
    editor.value = 'Unit price';
    editor.dispatchEvent(new workbook.window.Event('input'));
    workbook.key('Enter', {}, editor);
    await setImmediate();
    assert.deepEqual(workbook.requests[1], { method: 'POST', token: 'token-1', body: {
        version: 'v1', edit: { kind: 'renameTableHeader', sheet: sheetName, range: 'B2', name: 'Unit price' },
    } });

    assert.equal(workbook.element('cell-B2').textContent, 'Unit price');
    assert.equal(workbook.element('address').value, 'B3');
    workbook.element('undo').click();
    await setImmediate();
    assert.deepEqual(workbook.requests[2].body, { version: 'v2', history: 'h2', restore: 'h2' });
    assert.equal(workbook.element('cell-B2').textContent, 'Price');
});

test('table header double-click, F2 and typing preserve rejected text for retry and cancel', async t => {
    const workbook = await openWorkbook(t, headerView(),
        () => Response.json({ error: 'Enter a unique table header.' }, { status: 422 }), headerView(2, '007'));
    const { element, window } = workbook;
    const editor = element('cell-editor');
    workbook.select('B2');
    element('cell-B2').dispatchEvent(new window.MouseEvent('dblclick', { bubbles: true }));
    assertSameNode(workbook.document.activeElement, editor);
    workbook.key('Escape', {}, editor);
    workbook.key('F2');
    assert.equal(editor.value, 'Price');
    editor.value = ' ';
    editor.dispatchEvent(new window.Event('input'));
    workbook.key('Enter', {}, editor);
    assert.match(element('notice-text').textContent, /1 to 255/);
    workbook.key('Escape', {}, editor);
    assert.equal(workbook.requests.length, 1);
    workbook.key('R');
    assert.equal(editor.value, 'R');
    editor.value = 'Rich text';
    editor.dispatchEvent(new window.Event('input'));
    workbook.key('Tab', {}, editor);
    await setImmediate();
    assert.match(element('notice-text').textContent, /unique table header/);
    assertSameNode(workbook.document.activeElement, editor);
    assert.equal(editor.value, 'Rich text');
    assert.equal(element('cell-B2').textContent, 'Price');
    assert.equal(warnsBeforeUnload(workbook), true);
    editor.value = '007';
    editor.dispatchEvent(new window.Event('input'));
    workbook.key('Tab', {}, editor);
    await setImmediate();
    assert.equal(workbook.requests[2].body.edit.name, '007');
    assert.equal(element('address').value, 'C2');
    assert.equal(warnsBeforeUnload(workbook), false);
});

test('formula bar saves a table header as literal text after pending cell edits', async t => {
    const first = headerView(2);
    first.sheets[0].cells[0].value = 'New';
    const renamed = headerView(3, '=Rate');
    renamed.sheets[0].cells[0].value = 'New';
    const workbook = await openWorkbook(t, headerView(), first, renamed);
    workbook.edit('New');
    workbook.select('B2');
    workbook.edit('=Rate');
    workbook.key('s', { ctrlKey: true }, workbook.element('value'));
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.changes, [{ sheet: sheetName, address: 'A1', value: 'New' }]);
    assert.deepEqual(workbook.requests[2].body, { version: 'v2', history: 'h2',
        edit: { kind: 'renameTableHeader', sheet: sheetName, range: 'B2', name: '=Rate' } });
    assert.equal(workbook.element('cell-B2').textContent, '=Rate');
    assert.equal(warnsBeforeUnload(workbook), false);
});

test('table header draft survives a preliminary save that changes the header', async t => {
    const changed = headerView(2, 'Other header');
    changed.sheets[0].cells[0].value = 'New';
    const workbook = await openWorkbook(t, headerView(), changed);
    workbook.edit('New');
    workbook.select('B2');
    workbook.edit('Keep this');
    workbook.key('Enter', {}, workbook.element('value'));
    await setImmediate();
    assert.equal(workbook.requests.length, 2);
    assert.equal(workbook.element('cell-B2').textContent, 'Other header');
    assert.match(workbook.element('notice-text').textContent, /table changed/);
    assert.equal(workbook.element('value').value, 'Keep this');
    assert.equal(warnsBeforeUnload(workbook), true);
    workbook.key('Escape', {}, workbook.element('value'));
    assert.equal(workbook.element('value').value, 'Other header');
    assert.equal(warnsBeforeUnload(workbook), false);
});

test('table header conflict preserves the draft and exposes the native command for recovery', async t => {
    const request = Promise.withResolvers();
    const workbook = await openWorkbook(t, headerView(), () => request.promise);
    workbook.select('B2');
    workbook.edit('Keep this');
    workbook.key('Enter', {}, workbook.element('value'));
    await setImmediate();
    assert.equal(warnsBeforeUnload(workbook), true);
    assert.equal(workbook.element('value').readOnly, true);
    request.resolve(Response.json({}, { status: 409 }));
    await setImmediate();
    assert.equal(workbook.element('cell-B2').textContent, 'Price');
    assert.equal(workbook.element('value').value, 'Keep this');
    assert.equal(workbook.element('save').disabled, true);
    assert.equal(warnsBeforeUnload(workbook), true);
    assert.match(reviewStructure(workbook, workbook.document), /Rename table header\nKeep this/);
    assert.equal(workbook.requests.length, 2);
});

test('unlisted rich and formula table headers stay locked across edit paths', async t => {
    const data = headerView();
    data.sheets[0].cells.find(cell => cell.address === 'B2').formula = '="Price"';
    const workbook = await openWorkbook(t, data);
    for (const key of ['B2', 'C2']) {
        workbook.select(key);
        workbook.key('F2');
        workbook.key('x');
        assert.equal(workbook.element('cell-editor').hidden, true);
        assert.equal(workbook.element('value').readOnly, true);
        assert.equal(workbook.element('rename-table-header').disabled, true);
    }
    assert.equal(workbook.requests.length, 1);
});

for (const duplicate of [false, true]) {
    test(`chart selection ${duplicate ? 'blocks ambiguous titles' : 'deletes the selected title directly'}`, async t => {
        const initial = view();
        const chart = { title: 'Revenue', kind: 'line', start: { row: 3, column: 3, x: 0, y: 0 },
            end: { row: 15, column: 7, x: 0, y: 0 }, series: [{ name: 'Sales', values: [4, 8] }], labels: ['East', 'West'] };
        initial.sheets[0].charts = duplicate ? [chart, { ...chart, title: 'revenue' }] : [chart];
        const workbook = await openWorkbook(t, initial, view(2));
        workbook.select('B2:C4');
        const select = workbook.document.querySelector('.chart-select');
        select.click();
        assert.equal(select.getAttribute('aria-pressed'), 'true');
        const remove = workbook.document.querySelector('.chart-delete');
        const chartButton = workbook.element('editor-tab-chart');
        const chartTools = workbook.element('chart-tools');
        const deleteChart = chartTools.querySelector('[data-structure-command="deleteChart"]');
        assert.equal(chartButton.hidden, false);
        assert.equal(workbook.element('chart-tools-button').disabled, true);
        assert.equal(deleteChart.disabled, duplicate);
        assert.equal(remove.hidden, false);
        assert.equal(remove.disabled, duplicate);
        assert.equal(workbook.document.querySelectorAll('.chart-move, .chart-resize').length, duplicate ? 0 : 2);
        if (!duplicate) chartButton.click();
        deleteChart.click();
        assert.equal(workbook.dialog.open, false);
        assert.equal(workbook.requests.length, 1);
        if (duplicate) {
            assert.equal(workbook.context(workbook.document.querySelector('.workbook-chart svg')), false);
            return;
        }
        await setImmediate();
        assert.deepEqual(workbook.requests[1], { method: 'POST', token: 'token-1', body: {
            version: 'v1', edit: { kind: 'deleteChart', sheet: sheetName, range: 'B2:C4', name: 'Revenue' },
        } });
        assert.equal(workbook.element('address').value, 'B2:C4');
    });
}

test('toolbar focus preserves a formula draft and the current worksheet selection', async t => {
    const workbook = await openWorkbook(t, view());
    workbook.select('D2');
    workbook.key('F2');
    const editor = workbook.element('cell-editor');
    editor.value = '=SUM(A1';
    editor.dispatchEvent(new workbook.window.InputEvent('input', { inputType: 'insertText' }));
    workbook.element('help').focus();
    assert.equal(editor.hidden, false);
    assert.equal(editor.value, '=SUM(A1');
    assert.equal(workbook.element('cell-D2').textContent, '');
    assert.equal(workbook.element('address').value, 'D2');
    editor.focus();
    editor.dispatchEvent(new workbook.window.KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    assert.equal(editor.hidden, true);
    assert.equal(workbook.requests.length, 1);
});

function chartView(revision = 1, first = { row: 2, column: 3 }, end = { row: 15, column: 9 }) {
    const initial = view(revision);
    const worksheet = initial.sheets[0];
    worksheet.layout.defaultColumnWidth = 10;
    worksheet.charts = [{
        title: ' Revenue ', kind: 'line', start: { ...first, x: 0, y: 0 }, end: { ...end, x: 0, y: 0 },
        series: [{ name: 'Sales', values: [4, 8] }], labels: ['East', 'West'],
    }];
    return initial;
}

test('chart context commands use the chart clicked or focused without a second deletion prompt', async t => {
    const initial = chartView();
    const [revenue] = initial.sheets[0].charts;
    const forecast = { ...revenue, title: 'Forecast', start: { ...revenue.start, column: 9 },
        end: { ...revenue.end, column: 15 } };
    initial.sheets[0].charts.push(forecast);
    const saved = chartView(2);
    saved.sheets[0].charts = [forecast];
    const workbook = await openWorkbook(t, initial, saved);
    const { document, element } = workbook;
    const [first, second] = document.querySelectorAll('.workbook-chart');
    first.querySelector('.chart-select').click();
    assert.equal(workbook.context(second.querySelector('svg')), true);
    assert.equal(document.querySelector('[role="menu"]').getAttribute('aria-label'), 'Chart actions for Forecast');
    menuItem(workbook, 'Position chart').click();
    assert.equal(workbook.dialog.open, true);
    assert.equal(element('structure-selection').textContent, sheetName + ' · Forecast');
    assert.equal(element('structure-chart-range').value, 'J3:O15');
    element('structure-cancel').click();

    const control = first.querySelector('.chart-select');
    control.focus();
    assert.equal(workbook.key('ContextMenu', {}, control), true);
    menuItem(workbook, 'Delete chart').click();
    assert.equal(workbook.dialog.open, false);
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'deleteChart', sheet: sheetName, range: 'A1', name: 'Revenue' });
    assert.equal(document.querySelector('.chart-select').getAttribute('aria-label'), 'Select chart Forecast');
});

test('a peer version dismisses a chart menu before the refreshed workbook arrives', async t => {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const scope = { presenceScope: 'chart-workbook' };
    const delayedRead = Promise.withResolvers();
    const workbook = await openWorkbook(t, { ...chartView(), ...scope }, () => delayedRead.promise);
    const plot = workbook.document.querySelector('.workbook-chart svg');
    assert.equal(workbook.context(plot), true);
    const remove = menuItem(workbook, 'Delete chart');
    workbook.reportPeerVersion('v2');
    t.mock.timers.tick(5000);
    await setImmediate();
    assertNoNode(workbook.document.querySelector('[role="menu"]'));
    assert.equal(workbook.context(plot), false);
    remove.click();
    assert.equal(workbook.dialog.open, false);
    assert.deepEqual(workbook.requests.map(({ method }) => method), ['GET', 'GET']);
    delayedRead.resolve(Response.json({ ...chartView(2), ...scope }));
    await setImmediate();
    assert.equal(workbook.context(workbook.document.querySelector('.workbook-chart svg')), true);
});

test('plot clicks keep an invalid inline draft and focus chart selection once the draft can commit', async t => {
    const workbook = await openWorkbook(t, chartView());
    const { document, element, window, requests } = workbook;
    const editor = element('cell-editor');
    const plot = () => document.querySelector('.workbook-chart svg');
    const select = () => document.querySelector('.chart-select');
    workbook.key('F2');
    editor.value = 'x'.repeat(32768);
    editor.dispatchEvent(new window.Event('input', { bubbles: true }));
    const down = new window.MouseEvent('mousedown', { bubbles: true, cancelable: true });
    plot().dispatchEvent(down);
    assert.equal(down.defaultPrevented, true);
    plot().dispatchEvent(new window.MouseEvent('click', { bubbles: true, detail: 1 }));
    assertSameNode(document.activeElement, editor);
    assert.equal(editor.hidden, false);
    assert.equal(select().getAttribute('aria-pressed'), 'false');

    editor.value = 'Committed draft';
    editor.dispatchEvent(new window.Event('input', { bubbles: true }));
    for (const detail of [1, 2]) plot().dispatchEvent(new window.MouseEvent('click', { bubbles: true, detail }));
    assert.equal(editor.hidden, true);
    assert.equal(element('cell-A1').textContent, 'Committed draft');
    assert.equal(element('address').value, 'A1');
    assertSameNode(document.activeElement, select());
    assert.equal(select().getAttribute('aria-pressed'), 'true');
    assert.equal(requests.length, 1);
});

function chartControls(workbook) {
    const { document, element } = workbook;
    document.querySelector('.chart-select').click();
    return {
        move: document.querySelector('.chart-move'),
        resize: document.querySelector('.chart-resize'),
        preview: element('chart-position-preview'),
        range: element('structure-chart-range'),
    };
}

test('zoom keeps a minimum-height chart visible and selectable despite rounded row heights', async t => {
    const data = chartView(1, { row: 2, column: 5 }, { row: 7, column: 8 });
    const { document, element, window } = await openWorkbook(t, data);
    document.querySelector('.chart-select').click();
    const zoom = element('zoom-slider');
    for (const percent of [110, 101, 72]) {
        zoom.value = percent;
        zoom.dispatchEvent(new window.Event('input'));
        const chart = document.querySelector('.workbook-chart');
        assert.ok(chart, `Chart disappeared at ${percent}%`);
        assert.equal(chart.querySelector('.chart-select').getAttribute('aria-pressed'), 'true');
        assert.equal(chart.querySelector('svg').getAttribute('viewBox'), '0 0 210 100');
    }
});

test('moving a selected chart snaps through scroll and zoom and saves on release', async t => {
    const saved = chartView(2, { row: 4, column: 5 }, { row: 17, column: 11 });
    const workbook = await openWorkbook(t, chartView(), saved);
    const { window, element, document, grid, dialog, pointer, requests } = workbook;
    element('zoom-in').click();
    const { move, preview } = chartControls(workbook);
    assert.equal(move.getAttribute('aria-label'), 'Move chart Revenue');
    pointer(move, 'pointerdown', 290, 90);
    grid.scrollLeft = 77;
    grid.scrollTop = 22;
    grid.dispatchEvent(new window.Event('scroll'));
    assert.equal(preview.textContent, 'E4:J16');
    pointer(grid, 'pointermove', 367, 112);
    assert.equal(preview.textContent, 'F5:K17');
    assert.equal(preview.style.left, '431px');
    assert.equal(preview.style.top, '119px');
    assert.equal(document.querySelector('.workbook-chart').style.left, '277px');
    assert.equal(dialog.open, false);
    assert.equal(requests.length, 1);
    pointer(grid, 'pointerup', 367, 112);
    assert.equal(preview.hidden, true);
    assert.equal(dialog.open, false);
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'positionChart', sheet: sheetName, range: 'F5:K17', name: 'Revenue' });
    assert.equal(dialog.open, false);
    assert.equal(document.querySelector('.workbook-chart').style.left, '431px');
    assert.equal(element('cell-A1').textContent, 'Original');
});

test('resizing keeps the opposite corner and rejects a footprint below the renderer minimum', async t => {
    const saved = chartView(2, { row: 2, column: 3 }, { row: 9, column: 7 });
    const workbook = await openWorkbook(t, chartView(), saved);
    const { grid, dialog, pointer, requests } = workbook;
    const { resize, preview } = chartControls(workbook);
    assert.equal(resize.getAttribute('aria-label'), 'Resize chart Revenue');
    pointer(resize, 'pointerdown', 660, 315);
    pointer(grid, 'pointermove', 380, 115);
    assert.equal(preview.hidden, true);
    pointer(grid, 'pointerup', 380, 115);
    assert.equal(dialog.open, false);
    assert.equal(requests.length, 1);
    pointer(resize, 'pointerdown', 660, 315);
    pointer(grid, 'pointermove', 520, 195);
    assert.equal(preview.textContent, 'D3:G9');
    assert.equal(preview.style.width, '280px');
    assert.equal(preview.style.height, '140px');
    assert.equal(requests.length, 1);
    pointer(grid, 'pointerup', 520, 195);
    assert.equal(dialog.open, false);
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'positionChart', sheet: sheetName, range: 'D3:G9', name: 'Revenue' });
    assert.equal(workbook.document.querySelector('.workbook-chart').style.width, '280px');
    assert.equal(dialog.open, false);
});

test('keyboard positioning checks both cell counts and pixels and uses the selected chart title', async t => {
    const initial = chartView();
    initial.sheets[0].layout.columnWidths = { 1: 0, 3: 2, 4: 2, 5: 55 };
    initial.sheets[0].layout.rowHeights = { 1: 100, 2: 100 };
    const workbook = await openWorkbook(t, initial, chartView(2));
    const { element, dialog, requests } = workbook;
    assert.equal(element('editor-tab-chart').hidden, true);
    assert.equal(element('chart-tools-button').disabled, true);
    assert.equal(element('chart-tools').querySelector('[data-structure-command="positionChart"]').disabled, true);
    const { move, range } = chartControls(workbook);
    move.click(); // Keyboard activation dispatches a detail-zero click.
    assert.equal(dialog.open, true);
    assert.equal(range.value, 'D3:I15');
    workbook.submit();
    assert.match(element('structure-message').textContent, /different range/);
    for (const invalid of ['C3:D15', 'B1:A8', 'A3:F20', 'D3:I10001', 'B1:E2', 'E3:E15']) {
        workbook.input('range', invalid);
        workbook.submit();
        assert.match(element('structure-message').textContent, /at least 2 columns, 3 rows/);
    }
    assert.equal(requests.length, 1);
    workbook.input('range', ' $b$1 : $f$8 ');
    assertNoNode(dialog.querySelector('input[name="name"]:enabled'));
    assert.equal(element('structure-selection').textContent, sheetName + ' · Revenue');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'positionChart', sheet: sheetName, range: 'B1:F8', name: 'Revenue' });
});

for (const cancel of ['Escape', 'blur', 'pointercancel', 'lostpointercapture', 'no-op', 'other sheet']) {
    test(`chart drag cancels on ${cancel} without opening Apply or writing`, async t => {
        const workbook = await openWorkbook(t, chartView());
        const { grid, window, document, dialog, pointer, requests } = workbook;
        const { move, preview } = chartControls(workbook);
        pointer(move, 'pointerdown', 270, 80);
        pointer(grid, 'pointermove', 410, 120);
        assert.equal(preview.hidden, false);
        if (cancel === 'Escape') workbook.key('Escape');
        else if (cancel === 'blur') window.dispatchEvent(new window.Event('blur'));
        else if (cancel === 'other sheet') document.querySelector('#sheets button:nth-child(2)').click();
        else if (cancel !== 'no-op') pointer(grid, cancel, 410, 120);
        pointer(grid, 'pointerup', ...(cancel === 'no-op' ? [270, 80] : [410, 120]));
        assert.equal(grid.hasPointerCapture(1), false);
        assert.equal(preview.hidden, true);
        assert.equal(dialog.open, false);
        assert.equal(requests.length, 1);
    });
}

test('a reported peer revision cancels a chart drag before the refreshed workbook arrives', async t => {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const scope = { presenceScope: 'chart-workbook' };
    const delayedRead = Promise.withResolvers();
    const workbook = await openWorkbook(t, { ...chartView(), ...scope }, () => delayedRead.promise);
    const { grid, dialog, pointer, requests } = workbook;
    const { move, preview } = chartControls(workbook);
    pointer(move, 'pointerdown', 270, 80);
    pointer(grid, 'pointermove', 410, 120);
    assert.equal(preview.hidden, false);
    workbook.reportPeerVersion('v2');
    t.mock.timers.tick(5000);
    await setImmediate();
    assert.equal(preview.hidden, true);
    assert.equal(move.disabled, true);
    pointer(grid, 'pointerup', 410, 120);
    assert.equal(dialog.open, false);
    assert.deepEqual(requests.map(({ method }) => method), ['GET', 'GET']);
    delayedRead.resolve(Response.json({ ...chartView(2), ...scope }));
    await setImmediate();
    assert.equal(workbook.document.querySelector('.chart-move').disabled, false);
});

test('structure panels follow their trigger, yield focus outside and guard changed selections', async t => {
    const page = await openWorkbook(t, view(), view(2));
    const { element, document, dialog, grid } = page;
    element('structure').getBoundingClientRect = () => new page.window.DOMRect(80, 20, 32, 32);
    page.open('rowHeight');
    assert.ok(dialog.hasAttribute('data-editor-panel'));
    assert.equal(dialog.style.left, '80px');
    assert.equal(dialog.style.top, '57px');
    element('address').focus();
    assert.equal(dialog.open, false);
    assertSameNode(document.activeElement, element('address'));
    await setImmediate();

    page.open('rowHeight');
    page.input('size', '22');
    page.select('C3');
    assertSameNode(document.activeElement, grid);
    assert.equal(dialog.open, true);
    assert.equal(element('structure-size').value, '22');
    assert.equal(element('structure-apply').disabled, true);
    assert.match(element('structure-review').textContent, /Return to A1/);
    page.submit();
    assert.equal(page.requests.length, 1);
    page.select('A1');
    assert.equal(element('structure-apply').disabled, false);
    page.submit();
    await setImmediate();
    assert.deepEqual(page.requests[1].body.edit, { kind: 'rowHeight', sheet: sheetName, range: 'A1', size: 22 });
});

test('context panels anchor beside the clicked cell and dirty fields survive outside grid edits', async t => {
    const page = await openWorkbook(t, view());
    const { element, dialog, grid } = page;
    element('cell-A1').getBoundingClientRect = () => new page.window.DOMRect(35, 155, 110, 30);
    assert.equal(page.context(element('cell-A1')), true);
    menuItem(page, 'Apply borders').click();
    assert.equal(dialog.style.left, '150px');
    assert.equal(dialog.style.top, '155px');
    page.input('color', '#aa0011');
    page.pointer(grid, 'pointerdown', 320, 150);
    assert.equal(dialog.open, true);
    page.select('D2');
    page.edit('Edited');
    element('value').blur();
    page.select('A1');
    assert.equal(element('cell-D2').textContent, 'Edited');
    assert.equal(element('structure-apply').disabled, true);
    page.submit();
    assert.equal(page.requests.length, 1);
    page.key('Escape');
    assert.equal(dialog.open, false);
    assert.equal(element('cell-D2').textContent, 'Edited');
});

test('sort panel dismisses cleanly and never applies a changed selection', async t => {
    const page = await openWorkbook(t, scores());
    const { element, document } = page;
    page.select('B2:B3');
    element('sort-ascending').click();
    const dialog = element('sort-dialog');
    assert.ok(dialog.hasAttribute('data-editor-panel'));
    element('address').focus();
    assert.equal(dialog.open, false);
    assertSameNode(document.activeElement, element('address'));
    element('sort-ascending').click();
    dialog.querySelector('[value="selection"]').click();
    page.select('A2:A3');
    assert.equal(dialog.open, true);
    assert.equal(element('sort-apply').disabled, true);
    element('sort-form').requestSubmit(element('sort-apply'));
    assert.equal(element('cell-B2').textContent, '20');
    page.key('Escape');
    assert.equal(dialog.open, false);
    assert.equal(element('address').value, 'A2:A3');
});
