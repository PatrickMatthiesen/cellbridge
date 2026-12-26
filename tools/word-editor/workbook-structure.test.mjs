import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode } from './test-assets.mjs';
import {
    id, sheetName, cells, view, openWorkbook, warnsBeforeUnload, reviewStructure, recoveryAction, menuItem,
} from './workbook-structure.fixture.mjs';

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
        assertSameNode(workbook.document.activeElement, grid);
        assertNoNode(workbook.element('cell-A1'));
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

test('View hides and restores headings and the formula bar without changing worksheet data', async t => {
    const workbook = await openWorkbook(t, view());
    const { document, element, grid, key, requests } = workbook;
    workbook.select('D4');
    const box = element('selection').style;
    const origin = [parseFloat(box.left), parseFloat(box.top)];
    element('editor-tab-view').click();
    element('toggle-headings').click();
    assert.ok(grid.classList.contains('no-headings'));
    assertNoNode(grid.querySelector('.axis-actions[tabindex="0"]'));
    assert.deepEqual([parseFloat(box.left), parseFloat(box.top)], [origin[0] - 46, origin[1] - 28]);
    element('zoom-in').click();
    assert.equal(element('toggle-headings').checked, false);
    assert.deepEqual([box.left, box.top], ['210px', '66px']);
    element('toggle-headings').click();
    assert.deepEqual([box.left, box.top], ['256px', '97px']);
    assert.equal(grid.querySelectorAll('.axis-actions[tabindex="0"]').length, 2);
    element('toggle-formula-bar').click();
    assert.equal(element('formula-bar').hidden, true);
    assert.equal(key('g', { ctrlKey: true }), true);
    assert.equal(element('toggle-formula-bar').checked, true);
    assertSameNode(document.activeElement, element('address'));
    assert.equal(element('address').value, 'D4');
    assert.equal(element('formula-bar').hidden, false);
    assert.equal(requests.length, 1);
    assert.equal(element('save').disabled, true);
});

test('Fit measures used data or the selected range and leaves frozen cells visible', async t => {
    const data = view();
    data.sheets[0].cells.push({ ...cells('End')[0], address: 'L8' });
    Object.assign(data.sheets[0].layout, { frozenColumns: 1, frozenRows: 1 });
    const workbook = await openWorkbook(t, data);
    const { element, grid } = workbook;
    element('zoom-fit').click();
    assert.equal(element('zoom').value, '89');
    assert.equal(element('zoom-slider').value, '89');
    workbook.select('C4:H7');
    element('zoom-fit').click();
    const fitted = element('zoom').value;
    assert.ok(Number(fitted) > 150);
    element('zoom-fit').click();
    assert.equal(element('zoom').value, fitted);
    const selection = element('selection').style;
    assert.ok(parseFloat(selection.left) + parseFloat(selection.width) - grid.scrollLeft <= grid.clientWidth);
    assert.ok(parseFloat(selection.top) + parseFloat(selection.height) - grid.scrollTop <= grid.clientHeight);
    assert.equal(element('address').value, 'C4:H7');
    assert.equal(grid.scrollLeft, parseFloat(element('cell-B1').style.width));
    assert.equal(grid.scrollTop, 2 * parseFloat(element('cell-B1').style.height));
    assert.ok(element('cell-A1').matches('.frozen-row > .frozen-column'));
    assert.equal(workbook.requests.length, 1);
});

test('contextual tabs follow selection and Home can open the same table command as Insert', async t => {
    const workbook = await openWorkbook(t, view());
    const { document, element, dialog } = workbook;
    const home = element('editor-tab-home');
    const table = element('editor-tab-table');
    assert.equal(table.hidden, true);
    workbook.select('B3');
    assert.equal(table.hidden, false);
    table.click();
    assert.equal(table.getAttribute('aria-selected'), 'true');
    workbook.select('D1:E3');
    assert.equal(table.hidden, true);
    assert.equal(home.getAttribute('aria-selected'), 'true');
    const create = document.querySelector('[data-command-ref="table-tools-button"]');
    await new Promise(resolve => document.defaultView.requestAnimationFrame(resolve));
    assert.equal(create.disabled, false);
    create.click();
    assert.equal(home.getAttribute('aria-selected'), 'true');
    assert.equal(dialog.open, true);
    assert.equal(element('structureTableRange').value, 'D1:E3');
    element('structure-cancel').click();
    assert.equal(workbook.requests.length, 1);
});

test('View saves a single freeze origin and restores panes through worksheet history', async t => {
    const pinned = { ...view(2), history: 'h2' };
    Object.assign(pinned.sheets[0].layout, { frozenRows: 2, frozenColumns: 1 });
    const workbook = await openWorkbook(t, view(), pinned, { ...view(3), history: 'h3' },
        { ...pinned, version: 'v4', history: 'h4' });
    const { element, requests } = workbook;
    assert.equal(element('freeze-panes').disabled, true);
    assert.equal(element('unfreeze-panes').disabled, true);
    workbook.select('B3:C4');
    element('editor-tab-view').click();
    assert.equal(element('view-tools').hidden, false);
    element('freeze-panes').click();
    await setImmediate();
    assert.equal(element('view-tools').hidden, false);
    assert.deepEqual(requests[1].body, { version: 'v1', edit: { kind: 'freezePanes', sheet: sheetName, range: 'B3' } });
    assert.equal(element('unfreeze-panes').disabled, false);
    assert.ok(element('cell-A2').matches('.frozen-row > .frozen-column'));
    assert.equal(element('address').value, 'B3:C4');
    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[2].body, { version: 'v2', history: 'h2', restore: 'h2' });
    assert.equal(element('sheet').classList.contains('has-panes'), false);
    element('redo').click();
    await setImmediate();
    assert.ok(element('cell-A2').matches('.frozen-row > .frozen-column'));
});

test('View shortcuts apply the server response for each sheet and leave rejected changes unapplied', async t => {
    const settings = (revision, layout) => {
        const data = { ...view(revision), history: 'h' + revision };
        Object.assign(data.sheets[0].layout, layout);
        return data;
    };
    const { element, requests } = await openWorkbook(t, view(), settings(2, { frozenRows: 1 }),
        settings(3, { frozenColumns: 1 }), settings(4, {}), settings(5, { showGridLines: false }),
        settings(6, { showGridLines: true }),
        () => Response.json({ error: 'Open this protected worksheet view in Excel to edit it.' }, { status: 400 }));
    async function apply(id, kind, range) {
        element('editor-tab-view').click();
        element(id).click();
        await setImmediate();
        assert.deepEqual(requests.at(-1).body.edit, { kind, range, sheet: sheetName });
    }
    await apply('freeze-first-row', 'freezePanes', 'A2');
    assert.ok(element('cell-B1').closest('.frozen-row'));
    await apply('freeze-first-column', 'freezePanes', 'B1');
    assert.ok(element('cell-A2').matches('.frozen-column'));
    assertNoNode(element('cell-B1').closest('.frozen-row'));
    await apply('unfreeze-panes', 'freezePanes', 'A1');
    assert.equal(element('sheet').classList.contains('has-panes'), false);
    await apply('toggle-gridlines', 'hideGridlines', 'A1');
    assert.equal(element('toggle-gridlines').checked, false);
    assert.ok(element('sheet').classList.contains('no-grid-lines'));
    await apply('toggle-gridlines', 'showGridlines', 'A1');
    assert.equal(element('toggle-gridlines').checked, true);
    assert.equal(element('sheet').classList.contains('no-grid-lines'), false);
    await apply('freeze-first-row', 'freezePanes', 'A2');
    assert.match(element('notice-text').textContent, /protected worksheet view/);
    assert.equal(element('sheet').classList.contains('has-panes'), false);
});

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
    assert.equal(recoveryAction(workbook.document), null);
    workbook.input('name', '=[@Quantity]');
    assert.equal(workbook.element('structure-message').hidden, true);
    workbook.submit();
    await setImmediate();
    assert.equal(workbook.requests[2].body.edit.name, '=[@Quantity]');
    assert.equal(workbook.dialog.open, false);
    assert.equal(warnsBeforeUnload(workbook), false);
    assert.equal(recoveryAction(workbook.document), null);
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

function insertedRowView(revision, history, moved = 'Original', first = '') {
    const data = { ...view(revision, first), history };
    if (!first) data.sheets[0].cells = [];
    data.sheets[0].cells.push({ ...cells(moved)[0], address: 'A2' });
    return data;
}

test('Undo and Redo restore a row insert with the current history and serialize repeated clicks', async t => {
    const undoReply = Promise.withResolvers();
    const redoReply = Promise.withResolvers();
    const workbook = await openWorkbook(t, view(), insertedRowView(2, 'h2'), () => undoReply.promise,
        () => redoReply.promise);
    const { dialog, document, element, grid, requests } = workbook;
    workbook.clickCommand('insertRow');
    await setImmediate();
    assert.equal(element('cell-A2').textContent, 'Original');
    assert.equal(element('undo').disabled, false);

    grid.focus();
    grid.scrollTop = 5;
    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[2], {
        method: 'POST', token: 'token-2', body: { version: 'v2', history: 'h2', restore: 'h2' },
    });
    assert.equal(element('undo').disabled, false);
    assert.equal(element('redo').disabled, false);
    assert.equal(dialog.open, false);
    element('undo').click();
    workbook.key('z', { ctrlKey: true, repeat: true });
    workbook.key('z', { ctrlKey: true, shiftKey: true, repeat: true });
    assert.equal(requests.length, 3);

    undoReply.resolve(Response.json({ ...view(3), history: 'h3' }));
    await setImmediate();
    assert.equal(element('cell-A1').textContent, 'Original');
    assert.equal(element('cell-A2').textContent, '');
    assert.deepEqual(requests[3], {
        method: 'POST', token: 'token-3', body: { version: 'v3', history: 'h3', restore: 'h3' },
    });
    redoReply.resolve(Response.json(insertedRowView(4, 'h4')));
    await setImmediate();
    assert.equal(element('cell-A2').textContent, 'Original');
    assert.equal(element('undo').disabled, false);
    assert.equal(element('redo').disabled, true);
    assert.equal(dialog.open, false);
    assertSameNode(document.activeElement, grid);
    assert.equal(grid.scrollTop, 5);
    assert.equal(requests.length, 4);
});

test('row history interleaves with cell undo and redo before and after the insert', async t => {
    const workbook = await openWorkbook(t, view(), view(2, 'Before'), insertedRowView(3, 'h3', 'Before'),
        insertedRowView(4, 'h4', 'Before', 'After'), insertedRowView(5, 'h5', 'Before'),
        { ...view(6, 'Before'), history: 'h6' }, insertedRowView(7, 'h7', 'Before'));
    const { dialog, element, requests } = workbook;
    workbook.edit('Before');
    workbook.clickCommand('insertRow');
    await setImmediate();
    assert.equal(element('cell-A2').textContent, 'Before');
    assert.deepEqual(requests[2].body, { version: 'v2', edit: { kind: 'insertRow', sheet: sheetName, range: 'A1' } });

    workbook.edit('After');
    element('save').click();
    await setImmediate();
    assert.deepEqual(requests[3].body, {
        version: 'v3', history: 'h3', changes: [{ sheet: sheetName, address: 'A1', value: 'After' }],
    });
    assert.equal(element('cell-A1').textContent, 'After');
    element('undo').click();
    assert.equal(element('cell-A1').textContent, '');
    assert.equal(element('cell-A2').textContent, 'Before');
    assert.equal(requests.length, 4);

    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[4].body, {
        version: 'v4', history: 'h4', changes: [{ sheet: sheetName, address: 'A1', value: '' }],
    });
    assert.deepEqual(requests[5].body, { version: 'v5', history: 'h5', restore: 'h3' });
    assert.equal(element('cell-A1').textContent, 'Before');
    assert.equal(element('cell-A2').textContent, '');

    element('undo').click();
    assert.equal(element('cell-A1').textContent, 'Original');
    element('redo').click();
    assert.equal(element('cell-A1').textContent, 'Before');
    assert.equal(requests.length, 6);
    element('redo').click();
    await setImmediate();
    assert.deepEqual(requests[6].body, { version: 'v6', history: 'h6', restore: 'h6' });
    element('redo').click();
    assert.equal(element('cell-A1').textContent, 'After');
    assert.equal(element('cell-A2').textContent, 'Before');
    assert.equal(dialog.open, false);
    assert.equal(requests.length, 7);
});

test('renaming a worksheet flushes the draft and keeps cell undo and redo on the correct names', async t => {
    const newName = "December's figures";
    function renamed(revision, value) {
        const data = { ...view(revision, value), history: 'h' + revision };
        data.sheets[0].name = newName;
        return data;
    }
    const workbook = await openWorkbook(t, view(), view(2, 'Before'), renamed(3, 'Before'), renamed(4, 'After'),
        renamed(5, 'Before'), { ...view(6, 'Before'), history: 'h6' }, renamed(7, 'Before'));
    const { document, element, grid, requests } = workbook;
    workbook.edit('Before');
    const tab = element('sheets').children[0];
    tab.dispatchEvent(new workbook.window.MouseEvent('dblclick', { bubbles: true }));
    const input = element('sheet-name');
    assertSameNode(document.activeElement, input);
    assert.equal(input.value.substring(input.selectionStart, input.selectionEnd), sheetName);
    input.value = 'another SHEET';
    element('sheet-name-form').requestSubmit();
    assert.equal(input.getAttribute('aria-invalid'), 'true');
    assert.match(element('sheet-name-message').textContent, /already has that name/);
    assert.equal(requests.length, 1);
    input.value = newName;
    element('sheet-name-form').requestSubmit();
    await setImmediate();
    assert.deepEqual(requests[1].body.changes, [{ sheet: sheetName, address: 'A1', value: 'Before' }]);
    assert.deepEqual(requests[2].body.edit, { kind: 'renameSheet', sheet: sheetName, range: 'A1', name: newName });
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet ' + newName);
    assertSameNode(document.activeElement, element('sheets').children[0]);
    assert.equal(element('sheet-name-form').hidden, true);

    workbook.edit('After');
    element('save').click();
    await setImmediate();
    assert.deepEqual(requests[3].body.changes, [{ sheet: newName, address: 'A1', value: 'After' }]);
    element('undo').click();
    assert.equal(element('cell-A1').textContent, 'Before');
    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[4].body.changes, [{ sheet: newName, address: 'A1', value: 'Before' }]);
    assert.deepEqual(requests[5].body, { version: 'v5', history: 'h5', restore: 'h3' });
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet ' + sheetName);
    element('undo').click();
    assert.equal(element('cell-A1').textContent, 'Original');
    element('redo').click();
    assert.equal(element('cell-A1').textContent, 'Before');
    element('redo').click();
    await setImmediate();
    assert.deepEqual(requests[6].body, { version: 'v6', history: 'h6', restore: 'h6' });
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet ' + newName);
    element('redo').click();
    assert.equal(element('cell-A1').textContent, 'After');
    assert.equal(requests.length, 7);
});

test('tab actions duplicate and move a worksheet while keeping its selection and undo history', async t => {
    const copy = sheetName + ' (2)';
    const duplicated = { ...view(2), history: 'h2' };
    duplicated.sheets.splice(1, 0, { ...duplicated.sheets[0], name: copy });
    const moved = { ...view(3), history: 'h3' };
    moved.sheets.unshift(duplicated.sheets[1]);
    const workbook = await openWorkbook(t, view(), duplicated, moved, { ...duplicated, version: 'v4', history: 'h4' });
    const { element, requests, document } = workbook;
    workbook.select('D8');
    element('sheet-menu').click();
    assert.equal(menuItem(workbook, 'Move left').getAttribute('aria-disabled'), 'true');
    menuItem(workbook, 'Duplicate worksheet').click();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'duplicateSheet', sheet: sheetName, range: 'A1', name: copy });
    assertSameNode(document.activeElement, element('sheets').children[1]);
    assert.equal(element('address').value, 'D8');
    workbook.context(document.activeElement);
    menuItem(workbook, 'Move left').click();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'moveSheet', sheet: copy, range: 'A1', type: 'left' });
    assert.equal(element('sheets').children[0].getAttribute('aria-pressed'), 'true');
    element('undo').click();
    await setImmediate();
    assert.equal(requests[3].body.restore, 'h3');
    assert.equal(element('sheets').children[1].getAttribute('aria-pressed'), 'true');
    assert.equal(element('address').value, 'D8');
});

test('tab actions add, delete, undo and redo with the correct visible worksheet and keyboard focus', async t => {
    const initial = view();
    function withSheet(revision) {
        const data = { ...view(revision), history: 'h' + revision };
        data.sheets.push({ name: 'Sheet1', readOnly: false, cells: [], readOnlyRanges: [] });
        return data;
    }
    const workbook = await openWorkbook(t, initial, withSheet(2), { ...view(3), history: 'h3' },
        withSheet(4), { ...view(5), history: 'h5' });
    const { document, element, grid, requests, window } = workbook;
    element('add-sheet').click();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'addSheet', sheet: sheetName, range: 'A1', name: 'Sheet1' });
    const added = element('sheets').children[2];
    assert.equal(added.getAttribute('aria-pressed'), 'true');
    assertSameNode(document.activeElement, added);
    assert.equal(workbook.key('F10', { shiftKey: true }, added), true);
    assert.equal(document.querySelector('[role=menu]').getAttribute('aria-label'), 'Actions for Sheet1');
    workbook.key('Escape', {}, document.activeElement);
    assertSameNode(document.activeElement, added);
    assert.equal(workbook.context(added), true);
    const deleteItem = () => document.querySelector('[role=menuitem][aria-label="Delete worksheet"]');
    deleteItem().click();
    assert.equal(workbook.dialog.open, true);
    assert.ok(workbook.dialog.hasAttribute('data-editor-panel'));
    assert.equal(element('structure-selection').textContent, 'Sheet1');
    assert.match(element('structure-help').textContent, /all its contents/);
    assertSameNode(document.activeElement, element('structure-cancel'));
    workbook.key('Escape', {}, document.activeElement);
    assert.equal(requests.length, 2);
    assertSameNode(document.activeElement, added);

    element('sheet-menu').click();
    assert.equal(element('sheet-menu').getAttribute('aria-expanded'), 'true');
    deleteItem().click();
    assert.equal(requests.length, 2);
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'deleteSheet', sheet: 'Sheet1', range: 'A1' });
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Another sheet');
    assertSameNode(document.activeElement, element('sheets').children[1]);
    element('undo').click();
    await setImmediate();
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Sheet1');
    element('redo').click();
    await setImmediate();
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Another sheet');
});

test('sheet management guards the last sheet, read-only tabs and in-flight cell saves', async t => {
    const initial = view();
    initial.sheets.length = 1;
    const delayed = Promise.withResolvers();
    const workbook = await openWorkbook(t, initial, () => delayed.promise);
    const { document, element, requests, window } = workbook;
    element('sheet-menu').click();
    const remove = document.querySelector('[role=menuitem][aria-label="Delete worksheet"]');
    assert.equal(remove.getAttribute('aria-disabled'), 'true');
    window.confirm = () => { assert.fail('Deletion should be unavailable'); };
    remove.click();
    workbook.key('Escape', {}, remove);
    assert.equal(requests.length, 1);

    workbook.edit('Pending');
    element('save').click();
    await setImmediate();
    assert.equal(element('add-sheet').disabled, true);
    assert.equal(element('sheet-menu').disabled, true);
    assert.equal(workbook.context(element('sheets').children[0]), false);
    element('add-sheet').click();
    assert.equal(requests.length, 2);
    const saved = view(2, 'Pending');
    saved.sheets.length = 1;
    delayed.resolve(Response.json(saved));
    await setImmediate();
    assert.equal(element('add-sheet').disabled, false);

    initial.canEdit = initial.canWrite = false;
    const viewOnly = await openWorkbook(t, initial);
    assert.equal(viewOnly.element('add-sheet').disabled, true);
    assert.equal(viewOnly.element('sheet-menu').disabled, true);
    assert.equal(viewOnly.context(viewOnly.element('sheets').children[0]), false);
});

test('a worksheet name rejected by the server can be corrected inline', async t => {
    const sheet = { name: 'New plan', readOnly: false, cells: [], readOnlyRanges: [] };
    const saved = { ...view(2), history: 'h2' };
    saved.sheets.push(sheet);
    const workbook = await openWorkbook(t, view(), () => Response.json({
        error: 'The sheet name is invalid or already in use.',
    }, { status: 422 }), saved);
    const { document, element, requests } = workbook;
    element('add-sheet').click();
    await setImmediate();
    const input = element('sheet-name');
    assertSameNode(document.activeElement, input);
    assert.equal(input.value, 'Sheet1');
    assert.equal(element('sheet-name-label').textContent, 'Name the new worksheet');
    assert.match(element('sheet-name-message').textContent, /already in use/);
    input.value = sheet.name;
    element('sheet-name-form').requestSubmit();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'addSheet', sheet: sheetName, range: 'A1', name: sheet.name });
    assert.equal(element('sheet-name-form').hidden, true);
    assert.equal(document.activeElement.textContent, sheet.name);
});

test('print preview keeps the selected worksheet until it closes after a peer deletes the sheet', async t => {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const latest = { ...view(2), presenceScope: 'print' };
    latest.sheets.shift();
    latest.sheets[0].cells = cells('Replacement');
    const workbook = await openWorkbook(t, { ...view(), presenceScope: 'print' }, latest);
    const { element, change, requests } = workbook;
    workbook.select('A1');
    element('print').click();
    change(element('print-scope'), 'selection');
    workbook.reportPeerVersion('v2');
    t.mock.timers.tick(5000);
    await setImmediate();
    change(element('print-orientation'), 'landscape');
    assert.equal(element('print-pages').textContent, 'Original');
    assert.equal(requests.length, 1);
    element('print-back').click();
    t.mock.timers.tick(5000);
    await setImmediate();
    assert.equal(requests.length, 2);
    assert.equal(element('cell-A1').textContent, 'Replacement');
});

test('a peer version blocks stale row undo during refresh and clears the history token', async t => {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const scope = { presenceScope: 'row-history' };
    const peerRead = Promise.withResolvers();
    const workbook = await openWorkbook(t, { ...view(), ...scope }, { ...insertedRowView(2, 'h2'), ...scope },
        () => peerRead.promise, view(4, 'Local'));
    const { element, requests } = workbook;
    workbook.clickCommand('insertRow');
    await setImmediate();
    assert.equal(element('undo').disabled, false);
    workbook.reportPeerVersion('v3');
    t.mock.timers.tick(5000);
    await setImmediate();
    assert.deepEqual(requests.map(({ method }) => method), ['GET', 'POST', 'GET']);
    assert.equal(requests[2].body, undefined);
    const disabledDuringRefresh = element('undo').disabled;
    element('undo').click();
    workbook.key('z', { ctrlKey: true });
    await setImmediate();
    assert.equal(requests.length, 3);
    assert.equal(disabledDuringRefresh, true);
    peerRead.resolve(Response.json({ ...view(3, 'Peer'), ...scope }));
    await setImmediate();
    assert.equal(element('cell-A1').textContent, 'Peer');
    assert.equal(element('undo').disabled, true);
    assert.equal(element('redo').disabled, true);
    element('undo').click();
    workbook.edit('Local');
    element('save').click();
    await setImmediate();
    assert.deepEqual(requests[3].body, { version: 'v3', changes: [{ sheet: sheetName, address: 'A1', value: 'Local' }] });
    assert.equal(requests.length, 4);
});

for (const [status, error] of [
    [410, 'The workbook revision needed for this undo or redo is no longer available.'],
    [422, 'The workbook restore proof is missing or invalid.'],
]) test(`an unavailable row restore (${status}) clears the queued history and leaves the worksheet editable`, async t => {
    const pending = Promise.withResolvers();
    const workbook = await openWorkbook(t, view(), insertedRowView(2, 'h2'),
        () => pending.promise,
        insertedRowView(3, 'h3', 'Original', 'Keep editing'));
    const { dialog, document, element, requests } = workbook;
    workbook.clickCommand('insertRow');
    await setImmediate();
    assert.equal(element('undo').disabled, false);
    element('undo').click();
    await setImmediate();
    element('undo').click();
    element('redo').click();
    pending.resolve(Response.json({ error }, { status }));
    await setImmediate();
    assert.deepEqual(requests[2].body, { version: 'v2', history: 'h2', restore: 'h2' });
    assert.equal(element('cell-A2').textContent, 'Original');
    assert.equal(element('notice-text').textContent, error);
    assert.equal(element('undo').disabled, true);
    assert.equal(element('redo').disabled, true);
    assert.equal(recoveryAction(document), null);
    element('undo').click();
    workbook.edit('Keep editing');
    assert.equal(element('save').disabled, false);
    assert.equal(dialog.open, false);
    assert.equal(requests.length, 3);
    element('save').click();
    await setImmediate();
    assert.deepEqual(requests[3].body, {
        version: 'v2', history: 'h2', changes: [{ sheet: sheetName, address: 'A1', value: 'Keep editing' }],
    });
    assert.equal(element('cell-A1').textContent, 'Keep editing');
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
        assert.equal(workbook.element('print').disabled, false);
        assert.equal(workbook.element('toggle-gridlines').disabled, true);
        assert.equal(workbook.element('freeze-first-row').disabled, true);
        assert.equal(workbook.element('toggle-headings').disabled, false);
        assert.equal(workbook.element('toggle-formula-bar').disabled, false);
        assert.equal(workbook.element('table-tools-button').disabled, true);
        assert.equal(workbook.element('chart-tools-button').disabled, true);
        workbook.element('structure').click();
        assert.equal(workbook.element('row-column-tools').hidden, true);
        const shortcuts = [...workbook.document.querySelectorAll('[data-structure-command]')];
        assert.ok(shortcuts.every(button => button.disabled));
        assert.equal(workbook.element('extend').disabled, false);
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
        workbook.clickCommand('insertRow');
        await setImmediate();
        assert.equal(workbook.dialog.open, false);
        assert.match(workbook.element('notice-text').textContent, message);
        assert.equal(workbook.element('save-status').textContent, 'Reload required');
        const draft = reviewStructure(workbook, workbook.document);
        assert.match(draft, /Insert row/i);
        assert.match(draft, /Sales figures.*A1/);
        assert.equal(workbook.element('structure').disabled, true);
        assert.equal(workbook.requests.length, 2);
    });
}

function stageRowHeight(workbook, size) {
    workbook.open('rowHeight');
    workbook.input('size', String(size));
    workbook.submit();
    assert.equal(workbook.dialog.open, false);
    assert.equal(workbook.requests.length, 1);
}

for (const [command, direct] of [['deleteRow', true], ['rowHeight', false]]) {
    test(`reconciling a cell conflict stops ${command} until the selection is reviewed`, async t => {
        const saved = view(3, 'Local');
        saved.sheets[0].layout.rowHeights = { 1: 24 };
        const workbook = await openWorkbook(t, view(), () => Response.json({}, { status: 409 }), view(2), saved);
        workbook.edit('Local');
        stageRowHeight(workbook, 24);
        if (direct) workbook.clickCommand(command);
        else {
            workbook.open(command);
            workbook.input('size', '0');
            workbook.submit();
        }
        await setImmediate();
        assert.deepEqual(workbook.requests.map(request => request.method), ['GET', 'POST', 'GET', 'POST']);
        for (const [index, version] of [[1, 'v1'], [3, 'v2']]) {
            assert.deepEqual(workbook.requests[index].body, {
                version, changes: [{ sheet: sheetName, address: 'A1', value: 'Local' }],
                dimensions: [{ sheet: sheetName, axis: 'row', index: 1, size: 24 }]
            });
        }
        assert.match(workbook.element(direct ? 'notice-text' : 'structure-message').textContent, /review the selection/);
        assert.equal(workbook.dialog.open, !direct);
        if (!direct) assert.equal(workbook.element('structure-apply').disabled, true);
    });
}

test('a concurrent resize blocks the whole retry and compares the local and latest heights', async t => {
    const latest = view(2);
    latest.sheets[0].layout.rowHeights = { 1: 32 };
    const workbook = await openWorkbook(t, view(), () => Response.json({}, { status: 409 }), latest);
    workbook.edit('Local');
    stageRowHeight(workbook, 24);
    workbook.element('save').click();
    await setImmediate();
    assert.deepEqual(workbook.requests.map(request => request.method), ['GET', 'POST', 'GET']);
    assert.equal(workbook.element('structure').disabled, true);
    recoveryAction(workbook.document).click();
    const [local, comparison] = workbook.element('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Row 1 height: 24/);
    assert.match(local.value, /Value: Local/);
    assert.match(comparison.value, /Row 1 height: 32/);
});

test('a rejected cell and size save keeps both in recovery and never posts the hide command', async t => {
    const saved = view(2, 'Keep this');
    saved.sheets[0].layout.rowHeights = { 1: 24 };
    saved.sheets[0].layout.columnWidths = { 1: 18.75 };
    const workbook = await openWorkbook(t, view(), () => Response.json({ error: 'The worksheet is locked.' }, { status: 423 }), saved);
    workbook.edit('Keep this');
    stageRowHeight(workbook, 24);
    workbook.open('columnWidth');
    workbook.input('size', '18.75');
    workbook.submit();
    assert.equal(workbook.requests.length, 1);
    workbook.open('rowHeight');
    workbook.input('size', '0');
    workbook.submit();
    await setImmediate();
    assert.equal(workbook.requests.length, 2);
    assert.deepEqual(workbook.requests[1].body, {
        version: 'v1', changes: [{ sheet: sheetName, address: 'A1', value: 'Keep this' }],
        dimensions: [
            { sheet: sheetName, axis: 'row', index: 1, size: 24 },
            { sheet: sheetName, axis: 'column', index: 1, size: 18.75 }
        ]
    });
    assert.match(workbook.element('structure-message').textContent, /worksheet is locked/);
    workbook.element('structure-cancel').click();
    assert.equal(workbook.element('value').value, 'Keep this');
    assert.equal(workbook.element('save').disabled, false);
    const local = reviewStructure(workbook, workbook.document);
    assert.match(local, /Value: Keep this/);
    assert.match(local, /Row 1 height: 24/);
    assert.match(local, /Column A width: 18\.75/);
    assert.equal(warnsBeforeUnload(workbook), true);
    workbook.element('save').click();
    await setImmediate();
    assert.equal(workbook.requests.length, 3);
    assert.deepEqual(workbook.requests[2].body, workbook.requests[1].body);
    assert.equal(warnsBeforeUnload(workbook), false);
});
