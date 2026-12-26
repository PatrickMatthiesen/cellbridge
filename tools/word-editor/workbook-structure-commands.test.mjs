import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode } from './test-assets.mjs';
import {
    sheetName, view, openWorkbook, warnsBeforeUnload, reviewStructure, recoveryAction,
} from './workbook-structure.fixture.mjs';

const directCommands = new Set(['insertRow', 'insertColumn', 'deleteRow', 'deleteColumn', 'merge', 'split',
    'deleteTable', 'toggleTableTotals', 'clearRules']);

for (const [command, options, expected, selection = 'B2:C4', prepareView] of [
    ['insertRow', {}, {}],
    ['deleteRow', {}, {}],
    ['insertColumn', {}, {}],
    ['deleteColumn', {}, {}],
    ['rowHeight', { size: '23.5' }, { size: 23.5 }],
    ['columnWidth', { size: '18.75' }, { size: 18.75 }],
    ['merge', {}, {}, 'E2:F4'],
    ['split', {}, {}, 'E6', initial => {
        initial.sheets[0].layout.merges = [{ startRow: 6, startColumn: 5, endRow: 7, endColumn: 6 }];
    }],
    ['border', { color: '#104a6b' }, { color: '#104A6B' }],
    ['createTable', {}, { header: true, headerRenames: [] }, 'E2:F4'],
    ['resizeTable', { range: '$B$2:$D$6' }, { range: 'B2:D6' }, 'C3'],
    ['styleTable', { type: 'TableStyleMedium9' }, { type: 'TableStyleMedium9' }],
    ['toggleTableTotals', {}, {}, 'C3'],
    ['setTableColumnFormula', { name: '=[@Price]*[@Quantity]' }, { name: '=[@Price]*[@Quantity]' }, 'C3'],
    ['deleteTable', {}, {}],
    ['addChart', { type: 'line', name: ' Trend ' }, { type: 'line', name: 'Trend' }],
    ['addChart', { type: 'column' }, { type: 'column' }],
    ['addChart', { type: 'pie' }, { type: 'pie' }],
    ['addRule', { operator: 'lessThan', value: '-2.5', color: '#eccf65' },
        { type: 'comparison', operator: 'lessThan', value: -2.5, color: '#ECCF65' }],
    ['addRule', { type: 'colorScale' }, { type: 'colorScale' }],
    ['addRule', { type: 'dataBar' }, { type: 'dataBar' }],
    ['clearRules', {}, {}],
]) {
    test(`posts ${command}${options.type ? ' ' + options.type : ''} from the current worksheet and range`, async t => {
        const initial = view();
        prepareView?.(initial);
        const workbook = await openWorkbook(t, initial, { ...view(2, 'Refreshed'), history: 'h2' });
        workbook.select(selection);
        if (directCommands.has(command)) {
            workbook.clickCommand(command);
            assert.equal(workbook.dialog.open, false);
        } else {
            workbook.open(command);
            if (command === 'createTable') {
                assert.equal(workbook.dialog.querySelector('fieldset:not([hidden]) [name="range"]:enabled').value, selection);
                assert.equal(workbook.dialog.querySelector('fieldset:not([hidden]) [name="header"]:enabled').checked, true);
            }
            for (const [name, value] of Object.entries(options)) workbook.input(name, value);
            workbook.submit();
        }
        await setImmediate();
        assert.deepEqual(workbook.requests[1], { method: 'POST', token: 'token-1', body: {
            version: 'v1', edit: { kind: command, sheet: sheetName, range: selection, ...expected },
        } });
        assert.equal(workbook.requests.length, 2);
        assert.equal(workbook.dialog.open, false);
        assert.equal(workbook.inspector.hidden, true);
        assert.equal(workbook.element('undo').disabled, false);
        assert.equal(workbook.element('address').value, selection);
        assert.equal(workbook.element('cell-A1').textContent, 'Refreshed');
    });
}


test('structure drafts warn on changed visible fields and clear on revert and cancel', async t => {
    const workbook = await openWorkbook(t, view());
    const { change, element, window } = workbook;
    workbook.select('B3');
    workbook.open('setTableColumnFormula');
    assert.equal(warnsBeforeUnload(workbook), false);
    const formula = element('structure-column-formula');
    formula.value = '=[@Price]';
    formula.dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.equal(warnsBeforeUnload(workbook), true);
    assert.equal(element('save').disabled, true);
    assert.equal(element('save-status').textContent, 'Draft');
    change(formula, '');
    assert.equal(element('save-status').textContent, 'Saved');
    assert.equal(warnsBeforeUnload(workbook), false);
    change(formula, '=[@Quantity]');
    element('structure-cancel').click();
    assert.equal(warnsBeforeUnload(workbook), false);

    workbook.open('rowHeight');
    const size = element('structure-size');
    change(size, '28');
    assert.equal(warnsBeforeUnload(workbook), true);
    element('structure-cancel').click();
    assert.equal(warnsBeforeUnload(workbook), false);

    workbook.open('addRule');
    const comparison = element('structure-comparison').querySelector('[name="value"]');
    change(comparison, '123');
    assert.equal(warnsBeforeUnload(workbook), true);
    change(element('structure-rule-type'), 'dataBar');
    assert.equal(warnsBeforeUnload(workbook), true);
    change(element('structure-rule-type'), 'comparison');
    change(comparison, '');
    assert.equal(warnsBeforeUnload(workbook), false);
    element('inspector-cancel').click();

    workbook.select('B2:C4');
    workbook.open('addChart');
    workbook.input('name', 'Draft chart');
    assert.equal(warnsBeforeUnload(workbook), true);
    element('structure-cancel').click();
    assert.equal(warnsBeforeUnload(workbook), false);
    workbook.open('addChart');
    assert.equal(warnsBeforeUnload(workbook), false);
    assert.deepEqual(workbook.requests.map(request => request.method), ['GET']);
});

test('a precise column width stays local until the cell edits save and can be undone independently', async t => {
    const saved = view(2, 'Keep this cell edit');
    saved.sheets[0].layout.columnWidths = { 1: 18.75, 2: 18.75 };
    const workbook = await openWorkbook(t, view(), saved);
    workbook.edit('Keep this cell edit');
    workbook.select('A1:B1');
    workbook.open('columnWidth');
    workbook.input('size', '18.75');
    workbook.submit();
    await setImmediate();
    assert.equal(workbook.dialog.open, false);
    assert.equal(workbook.requests.length, 1);
    assert.equal(warnsBeforeUnload(workbook), true);
    workbook.open('columnWidth');
    assert.equal(workbook.element('structure-size').value, '18.75');
    workbook.element('structure-cancel').click();
    workbook.element('undo').click();
    workbook.open('columnWidth');
    assert.equal(workbook.element('structure-size').value, '8.43');
    workbook.element('structure-cancel').click();
    workbook.element('redo').click();
    workbook.element('save').click();
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body, {
        version: 'v1', changes: [{ sheet: sheetName, address: 'A1', value: 'Keep this cell edit' }],
        dimensions: [1, 2].map(index => ({ sheet: sheetName, axis: 'column', index, size: 18.75 }))
    });
    assert.equal(warnsBeforeUnload(workbook), false);
});

test('a hide-row draft stays protected through the preceding cell save and clears on success', async t => {
    const cellSave = Promise.withResolvers();
    const structureSave = Promise.withResolvers();
    const workbook = await openWorkbook(t, view(), () => cellSave.promise, () => structureSave.promise);
    workbook.edit('Keep this cell edit');
    workbook.open('rowHeight');
    workbook.input('size', '0');
    workbook.submit();
    await setImmediate();
    assert.equal(warnsBeforeUnload(workbook), true);
    assert.deepEqual(workbook.requests[1].body.changes, [{ sheet: sheetName, address: 'A1', value: 'Keep this cell edit' }]);
    workbook.submit();
    workbook.element('structure-cancel').click();
    const cancel = new workbook.window.Event('cancel', { cancelable: true });
    assert.equal(workbook.dialog.dispatchEvent(cancel), false);
    assert.equal(workbook.dialog.open, true);
    assert.equal(workbook.requests.length, 2);
    cellSave.resolve(Response.json(view(2, 'Keep this cell edit')));
    await setImmediate();
    assert.equal(warnsBeforeUnload(workbook), true);
    assert.equal(workbook.element('structure-size').matches(':disabled'), true);
    assert.deepEqual(workbook.requests[2].body.edit, { kind: 'rowHeight', sheet: sheetName, range: 'A1', size: 0 });
    structureSave.resolve(Response.json(view(3, 'Keep this cell edit')));
    await setImmediate();
    assert.equal(workbook.dialog.open, false);
    assert.equal(warnsBeforeUnload(workbook), false);
});

test('a rejected structural submission keeps the inline error and the fields editable without recovery', async t => {
    const workbook = await openWorkbook(t, view(),
        () => Response.json({ error: 'That column formula is unsupported.' }, { status: 422 }), view(2));
    workbook.select('B3');
    workbook.open('setTableColumnFormula');
    workbook.input('name', '=[@Price]');
    workbook.submit();
    await setImmediate();
    assert.equal(warnsBeforeUnload(workbook), true);
    assert.equal(workbook.dialog.open, true);
    assert.match(workbook.element('structure-message').textContent, /column formula is unsupported/);
    assert.equal(workbook.element('structure-column-formula').matches(':disabled'), false);
    assert.equal(workbook.element('structure-column-formula').value, '=[@Price]');
    assertNoNode(recoveryAction(workbook.document));
    workbook.input('name', '=[@Quantity]');
    assert.equal(workbook.element('structure-message').hidden, true);
    workbook.submit();
    await setImmediate();
    assert.equal(workbook.requests[2].body.edit.name, '=[@Quantity]');
    assert.equal(workbook.dialog.open, false);
    assert.equal(warnsBeforeUnload(workbook), false);
    assertNoNode(recoveryAction(workbook.document));
});

for (const [outcome, reply] of [
    ['a conflict', () => Response.json({}, { status: 409 })],
    ['an uncertain submission', () => { throw new Error('Connection lost'); }],
]) {
    test(`structure drafts freeze the submitted fields after ${outcome}`, async t => {
        const workbook = await openWorkbook(t, view(), reply);
        workbook.open('rowHeight');
        workbook.input('size', '28');
        workbook.submit();
        await setImmediate();
        assert.equal(workbook.element('structure-size').matches(':disabled'), true);
        assert.equal(workbook.element('structure-cancel').disabled, false);
        assert.equal(warnsBeforeUnload(workbook), true);
        const draft = reviewStructure(workbook);
        assert.match(draft, /Row height/i);
        assert.match(draft, /\b28\b/);
        workbook.element('structure-cancel').click();
        assert.equal(warnsBeforeUnload(workbook), false);
        assert.match(reviewStructure(workbook, workbook.document), /\b28\b/);
    });
}

test('a direct row insert flushes the open draft and blocks duplicate or conflicting UI actions', async t => {
    const cellSave = Promise.withResolvers();
    const structuralSave = Promise.withResolvers();
    const workbook = await openWorkbook(t, view(), () => cellSave.promise, () => structuralSave.promise);
    workbook.edit('Committed first');
    workbook.element('structure').click();
    assert.equal(workbook.element('row-column-tools').hidden, false);
    const insert = workbook.document.querySelector('[data-structure-command="insertRow"]');
    insert.click();
    assert.equal(workbook.dialog.open, false);
    assert.equal(insert.disabled, true);
    await setImmediate();
    assert.deepEqual(workbook.requests[1], { method: 'POST', token: 'token-1', body: {
        version: 'v1', changes: [{ sheet: sheetName, address: 'A1', value: 'Committed first' }],
    } });
    insert.click();
    workbook.element('sheets').lastElementChild.click();
    assert.equal(workbook.dialog.open, false);
    assert.equal(workbook.requests.length, 2);

    cellSave.resolve(Response.json(view(2, 'Committed first')));
    await setImmediate();
    assert.deepEqual(workbook.requests[2], { method: 'POST', token: 'token-2', body: {
        version: 'v2', edit: { kind: 'insertRow', sheet: sheetName, range: 'A1' },
    } });
    structuralSave.resolve(Response.json({ ...view(3), history: 'h3' }));
    await setImmediate();
    assert.equal(workbook.element('undo').disabled, false);
    assert.equal(workbook.dialog.open, false);
    assertSameNode(workbook.document.activeElement, workbook.element('grid'));
    assert.equal(workbook.element('save-status').textContent, 'Saved');
});
