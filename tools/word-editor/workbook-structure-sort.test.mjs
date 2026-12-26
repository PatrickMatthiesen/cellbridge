import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertSameNode } from './test-assets.mjs';
import {
    id, sheetName, cells, openWorkbook, scores,
} from './workbook-structure.fixture.mjs';

for (const scope of ['expanded', 'selection', 'cancel']) {
    test(`sort on one column with neighboring records honors ${scope}`, async t => {
        const workbook = await openWorkbook(t, scores());
        workbook.select('B2:B3');
        workbook.element('sort-ascending').click();
        const dialog = workbook.element('sort-dialog');
        assert.equal(dialog.open, true);
        assert.match(workbook.element('sort-key').textContent, /Column B is the sort key. Selected range B2:B3/);
        assert.match(workbook.element('sort-expanded-range').textContent, /A2:B3/);
        assert.match(workbook.element('sort-warning').textContent, /separate values/);
        const value = address => workbook.element('cell-' + address).textContent;
        assert.equal(value('A2'), 'Ada');
        assert.equal(value('B2'), '20');
        if (scope === 'cancel') workbook.element('sort-cancel').click();
        else {
            dialog.querySelector(`[value="${scope}"]`).click();
            workbook.element('sort-form').requestSubmit(workbook.element('sort-apply'));
        }
        assert.equal(dialog.open, false);
        assert.equal(value('A2'), scope === 'expanded' ? 'Ben' : 'Ada');
        assert.equal(value('B2'), scope === 'cancel' ? '20' : '10');
        assert.equal(value('A3'), scope === 'expanded' ? 'Ada' : 'Ben');
        assert.equal(value('B3'), scope === 'cancel' ? '10' : '20');
        assertSameNode(workbook.document.activeElement, workbook.element('grid'));
        if (scope === 'expanded') {
            workbook.element('undo').click();
            assert.equal(value('A2'), 'Ada');
            assert.equal(value('B2'), '20');
            workbook.element('redo').click();
            assert.equal(value('A2'), 'Ben');
            assert.equal(value('B2'), '10');
        }
        assert.equal(workbook.requests.length, 1);
    });
}

test('a queued sort close event preserves focus and the reopened sort range', async t => {
    const workbook = await openWorkbook(t, scores());
    const dialog = workbook.element('sort-dialog');
    const apply = workbook.element('sort-apply');
    workbook.select('A1:A3');
    workbook.element('sort-ascending').click();
    assert.equal(dialog.open, true);
    t.mock.method(dialog, 'close', () => dialog.removeAttribute('open'), { times: 1 });
    workbook.element('sort-cancel').click();
    assert.equal(dialog.open, false);

    workbook.select('B2:B3');
    workbook.element('sort-ascending').click();
    assert.equal(dialog.open, true);
    apply.focus();
    dialog.dispatchEvent(new workbook.window.Event('close'));
    assert.equal(workbook.document.activeElement.id, 'sort-apply');

    workbook.element('sort-form').requestSubmit(apply);
    assert.equal(dialog.open, false);
    assert.deepEqual(['A1', 'B1', 'A2', 'B2', 'A3', 'B3'].map(address =>
        workbook.element('cell-' + address).textContent), ['Name', 'Score', 'Ben', '10', 'Ada', '20']);
});

test('expanded sort keeps the header and autosaves the committed draft and moved values together', async t => {
    const sorted = scores();
    sorted.version = 'v2';
    for (const cell of sorted.sheets[0].cells) {
        cell.value = { A2: 'Ben', B2: '10', A3: 'Ada', B3: '30' }[cell.address] ?? cell.value;
    }
    const workbook = await openWorkbook(t, scores(), sorted);
    t.mock.timers.enable({ apis: ['setTimeout'] });
    Object.assign(workbook.document.defaultView, { setTimeout, clearTimeout });
    workbook.select('B2');
    workbook.edit('30');
    workbook.select('B1:B3');
    workbook.element('sort-ascending').click();
    t.mock.timers.tick(1500);
    await setImmediate();
    assert.equal(workbook.requests.length, 1);
    workbook.element('sort-header').click();
    workbook.element('sort-form').requestSubmit(workbook.element('sort-apply'));
    t.mock.timers.tick(1500);
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.changes.sort((a, b) => a.address.localeCompare(b.address)), [
        { sheet: sheetName, address: 'A2', value: 'Ben' },
        { sheet: sheetName, address: 'A3', value: 'Ada' },
        { sheet: sheetName, address: 'B2', value: '10' },
        { sheet: sheetName, address: 'B3', value: '30' },
    ]);
    assert.equal(workbook.element('cell-A1').textContent, 'Name');
    assert.equal(workbook.element('cell-B1').textContent, 'Score');
});

function sortRevision(revision, { sorted = false, peerAddress, local = false } = {}) {
    const data = scores();
    data.version = 'v' + revision;
    data.csrfToken = 'token-' + revision;
    const worksheet = data.sheets[0];
    worksheet.layout.tables = [{ range: { startRow: 1, startColumn: 1, endRow: 3, endColumn: 2 },
        name: 'Scores', header: true, style: null, showRowStripes: true }];
    for (const cell of worksheet.cells) {
        if (cell.address.endsWith('1')) cell.readOnly = true;
        if (cell.address[0] === 'A' && cell.address !== 'A1') cell.value = 'Alice';
        if (sorted && cell.rawType === 'number') cell.value = cell.address === 'B2' ? '10' : '20';
    }
    if (peerAddress === 'A2') worksheet.cells.find(cell => cell.address === 'A2').value = 'Bob';
    else if (peerAddress) worksheet.cells.push({ ...cells('Peer')[0], address: peerAddress });
    if (local) worksheet.cells.push({ ...cells('Local')[0], address: 'E2' });
    return data;
}

function sortScores(workbook, scope = 'expanded', range = 'B1:B3') {
    workbook.select(range);
    workbook.element('sort-ascending').click();
    const dialog = workbook.element('sort-dialog');
    assert.equal(dialog.open, true);
    assert.equal(workbook.element('sort-header').checked, true);
    assert.equal(workbook.element('sort-header').disabled, true);
    dialog.querySelector(`[value="${scope}"]`).click();
    workbook.element('sort-form').requestSubmit(workbook.element('sort-apply'));
    assert.equal(dialog.open, false);
}

test('sort acts immediately on the full table and its body, keeping records together and supporting undo', async t => {
    const data = sortRevision(1);
    data.sheets[0].cells.find(cell => cell.address === 'A3').value = 'Bob';
    const workbook = await openWorkbook(t, data);
    const { element } = workbook;
    for (const range of ['A1:B3', 'A2:B3']) {
        workbook.select(range);
        assert.equal(element('sort-descending').hasAttribute('aria-haspopup'), false);
        element('sort-descending').click();
        assert.equal(element('sort-dialog').open, false);
        assert.equal(element('cell-A1').textContent, 'Name');
        assert.equal(element('cell-B1').textContent, 'Score');
        assert.equal(element('cell-A2').textContent, 'Bob');
        assert.equal(element('cell-B2').textContent, '10');
        assert.equal(element('cell-B3').textContent, '20');
        element('undo').click();
        assert.equal(element('cell-A2').textContent, 'Alice');
        assert.equal(element('cell-B2').textContent, '20');
    }
    assert.equal(workbook.requests.length, 1);
});

test('sort keeps the scope choice when neighboring values extend past the table', async t => {
    const workbook = await openWorkbook(t, sortRevision(1, { peerAddress: 'C2' }));
    workbook.select('A1:B3');
    assert.equal(workbook.element('sort-descending').getAttribute('aria-haspopup'), 'dialog');
    workbook.element('sort-descending').click();
    assert.equal(workbook.element('sort-dialog').open, true);
    assert.match(workbook.element('sort-expanded-range').textContent, /A1:C3/);
    assert.equal(workbook.element('sort-header').disabled, true);
    assert.equal(workbook.element('undo').disabled, true);
});

test('sort checks the first data row of a known table even when the header is outside the selection', async t => {
    const data = sortRevision(1);
    data.sheets[0].layout.tables[0].range.endRow = 4;
    data.sheets[0].cells.find(cell => cell.address === 'B2').formula = '=10+10';
    const workbook = await openWorkbook(t, data);
    workbook.select('A2:B4');
    assert.equal(workbook.element('sort-descending').disabled, true);
    assert.equal(workbook.element('sort-ascending').disabled, true);
});

const sortConflict = () => Response.json({ error: 'The workbook changed.' }, { status: 409 });
const sortMethods = workbook => workbook.requests.map(request => request.method);

for (const [peerAddress, scope, retries] of [
    ['A2', 'expanded', false],
    ['C2', 'expanded', false],
    ['D2', 'expanded', true],
    ['A2', 'selection', true],
]) {
    test(`sort reconciliation checks ${peerAddress} with ${scope} scope`, async t => {
        const workbook = await openWorkbook(t, sortRevision(1), sortConflict, sortRevision(2, { peerAddress }),
            sortRevision(3, { sorted: true, peerAddress }));
        sortScores(workbook, scope);
        workbook.element('save').click();
        await setImmediate();
        assert.deepEqual(sortMethods(workbook), retries ? ['GET', 'POST', 'GET', 'POST'] : ['GET', 'POST', 'GET']);
        const changes = [
            { sheet: sheetName, address: 'B2', value: '10' },
            { sheet: sheetName, address: 'B3', value: '20' },
        ];
        assert.deepEqual(workbook.requests[1].body.changes, changes);
        if (retries) {
            assert.deepEqual(workbook.requests[3].body, { version: 'v2', changes });
            assert.equal(workbook.element('save-status').textContent, 'Saved');
        } else {
            assert.equal(workbook.element('save-status').textContent, 'Reload required');
            assert.equal(workbook.element('cell-A2').textContent, 'Alice');
        }
    });
}

test('sort reconciliation checks a row that was already in order', async t => {
    const initial = sortRevision(1);
    const peer = sortRevision(2);
    initial.sheets[0].cells.push({ ...cells('30')[0], rawType: 'number', address: 'B4' });
    peer.sheets[0].cells.push({ ...cells('30')[0], rawType: 'number', address: 'B5' });
    const workbook = await openWorkbook(t, initial, sortConflict, peer);
    sortScores(workbook, 'expanded', 'B1:B4');
    workbook.element('save').click();
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.changes.map(change => change.address), ['B2', 'B3']);
    assert.deepEqual(sortMethods(workbook), ['GET', 'POST', 'GET']);
    assert.equal(workbook.element('save-status').textContent, 'Reload required');
});

test('sort reconciliation prunes saved sort history when a disjoint edit merges', async t => {
    const workbook = await openWorkbook(t, sortRevision(1), sortRevision(2, { sorted: true }),
        sortConflict, sortRevision(3, { sorted: true, peerAddress: 'A2' }),
        sortRevision(4, { sorted: true, peerAddress: 'A2', local: true }));
    sortScores(workbook);
    workbook.element('save').click();
    await setImmediate();
    workbook.select('E2');
    workbook.edit('Local');
    workbook.element('save').click();
    await setImmediate();
    assert.deepEqual(sortMethods(workbook), ['GET', 'POST', 'POST', 'GET', 'POST']);
    assert.equal(workbook.element('save-status').textContent, 'Saved');
    workbook.element('undo').click();
    assert.equal(workbook.element('undo').disabled, true);
    assert.equal(workbook.element('cell-A2').textContent, 'Bob');
    assert.equal(workbook.element('cell-B2').textContent, '10');
});

for (const peerAddress of ['A2', 'D2']) {
    test(`sort reconciliation checks redo history after peer changes ${peerAddress}`, async t => {
        const workbook = await openWorkbook(t, sortRevision(1), sortConflict, sortRevision(2, { peerAddress }),
            sortRevision(3, { peerAddress, local: true }), sortRevision(4, { sorted: true, peerAddress, local: true }));
        workbook.select('E2');
        workbook.edit('Local');
        sortScores(workbook);
        workbook.element('undo').click();
        assert.equal(workbook.element('redo').disabled, false);
        workbook.element('save').click();
        await setImmediate();
        assert.deepEqual(sortMethods(workbook), ['GET', 'POST', 'GET', 'POST']);
        assert.equal(workbook.element('save-status').textContent, 'Saved');
        assert.equal(workbook.element('redo').disabled, peerAddress === 'A2');
        if (peerAddress === 'D2') {
            workbook.element('redo').click();
            workbook.element('save').click();
            await setImmediate();
            assert.equal(workbook.element('save-status').textContent, 'Saved');
            assert.deepEqual(workbook.requests[4].body.changes.map(change => change.address), ['B2', 'B3']);
        }
    });
}

test('sort reconciliation checks an unchanged cell after a redo', async t => {
    const workbook = await openWorkbook(t, sortRevision(1), sortConflict, sortRevision(2, { peerAddress: 'A2' }));
    sortScores(workbook);
    workbook.element('undo').click();
    workbook.element('redo').click();
    workbook.element('save').click();
    await setImmediate();
    assert.deepEqual(sortMethods(workbook), ['GET', 'POST', 'GET']);
    assert.equal(workbook.element('save-status').textContent, 'Reload required');
});

for (const firstPostSucceeds of [false, true]) {
    test(`sort reconciliation retains an in-flight ${firstPostSucceeds ? 'undo' : 'sort'} after redo is cleared`, async t => {
        const firstPost = Promise.withResolvers();
        const peer = sortRevision(3, { sorted: firstPostSucceeds, peerAddress: 'A2' });
        const responses = firstPostSucceeds ? [sortConflict, peer] : [peer];
        const workbook = await openWorkbook(t, sortRevision(1), () => firstPost.promise, ...responses);
        sortScores(workbook);
        workbook.element('save').click();
        await setImmediate();
        workbook.element('undo').click();
        workbook.select('E2');
        workbook.edit('Local');
        workbook.select('F2');
        assert.equal(workbook.element('redo').disabled, true);
        firstPost.resolve(firstPostSucceeds ? Response.json(sortRevision(2, { sorted: true })) : sortConflict());
        await setImmediate();
        assert.deepEqual(sortMethods(workbook), firstPostSucceeds ? ['GET', 'POST', 'POST', 'GET'] : ['GET', 'POST', 'GET']);
        assert.equal(workbook.element('save-status').textContent, 'Reload required');
        assert.equal(workbook.element('cell-B2').textContent, '20');
        assert.equal(workbook.element('cell-E2').textContent, 'Local');
    });
}

test('a sort above the cell change limit leaves the range unchanged', async t => {
    const initial = scores();
    initial.sheets[0].cells = Array.from({ length: 1002 }, (_, index) => ({
        ...cells(String(1002 - index))[0], address: 'B' + (index + 2), rawType: 'number',
    }));
    const workbook = await openWorkbook(t, initial);
    workbook.select('B2:B1003');
    workbook.element('sort-ascending').click();
    assert.equal(workbook.element('sort-scope').hidden, true);
    workbook.element('sort-form').requestSubmit(workbook.element('sort-apply'));
    assert.equal(workbook.element('sort-dialog').open, true);
    assert.match(workbook.element('sort-message').textContent, /1,000 cell changes/);
    assert.equal(workbook.element('cell-B2').textContent, '1002');
    assert.equal(workbook.element('undo').disabled, true);
    assert.equal(workbook.requests.length, 1);
});

test('sort orders numeric and text keys by their stored types and saves both types', async t => {
    const initial = scores();
    const cells = (keys, labels) => keys.flatMap(([value, rawType], index) => [
        { address: 'A' + (index + 2), value, rawType, formula: null, readOnly: false },
        { address: 'B' + (index + 2), value: labels[index], rawType: 'string', formula: null, readOnly: false },
    ]);
    const raw = '0.33333333333333331';
    initial.sheets[0].cells = cells([['1E5', 'string'], ['12.0', 'string'], ['20', 'number'], [raw, 'number'],
        ['', 'blank'], ['', 'string']], ['exponent', 'decimal text', 'twenty', 'decimal number', 'blank', 'empty text']);
    const saved = scores();
    saved.version = 'v2';
    saved.sheets[0].cells = cells([[raw, 'number'], ['20', 'number'], ['', 'string'], ['12.0', 'string'],
        ['1E5', 'string'], ['', 'blank']], ['decimal number', 'twenty', 'empty text', 'decimal text', 'exponent', 'blank']);
    const workbook = await openWorkbook(t, initial, saved);
    workbook.select('A2:B7');
    workbook.element('sort-ascending').click();
    workbook.element('sort-form').requestSubmit(workbook.element('sort-apply'));
    assert.deepEqual(['B2', 'B3', 'B4', 'B5', 'B6', 'B7'].map(address => workbook.element('cell-' + address).textContent),
        ['decimal number', 'twenty', 'empty text', 'decimal text', 'exponent', 'blank']);
    workbook.key('s', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.changes.filter(change => change.address.startsWith('A')), [
        { sheet: sheetName, address: 'A2', value: raw, literalType: 'number' },
        { sheet: sheetName, address: 'A3', value: '20' },
        { sheet: sheetName, address: 'A4', value: '', literalType: 'string' },
        { sheet: sheetName, address: 'A5', value: '12.0', literalType: 'string' },
        { sheet: sheetName, address: 'A6', value: '1E5', literalType: 'string' },
        { sheet: sheetName, address: 'A7', value: '' },
    ]);
});

test('sort rejects the entire move if a value cannot be saved as a number', async t => {
    const initial = scores();
    const precise = initial.sheets[0].cells.find(cell => cell.address === 'A2');
    Object.assign(precise, { value: '0.' + '1'.repeat(31), rawType: 'number' });
    const workbook = await openWorkbook(t, initial);
    workbook.select('B2:B3');
    workbook.element('sort-ascending').click();
    workbook.element('sort-form').requestSubmit(workbook.element('sort-apply'));
    assert.equal(workbook.element('sort-dialog').open, true);
    assert.match(workbook.element('sort-message').textContent, /supported numeric limits/);
    assert.equal(workbook.element('cell-B2').textContent, '20');
    assert.equal(workbook.element('undo').disabled, true);
    workbook.element('sort-cancel').click();
    workbook.select('A2');
    assert.equal(workbook.element('value').value, precise.value);
});

test('sort is unavailable for a full-grid selection', async t => {
    const workbook = await openWorkbook(t, scores());
    workbook.select('A1:DX10000');
    assert.equal(workbook.element('sort-ascending').disabled, true);
    assert.equal(workbook.element('sort-descending').disabled, true);
    assert.equal(workbook.requests.length, 1);
});

for (const [restriction, modify] of [
    ['formula', sheet => { sheet.cells.find(cell => cell.address === 'B2').formula = '=1+2'; }],
    ['read-only cell', sheet => { sheet.cells.find(cell => cell.address === 'B2').readOnly = true; }],
    ['read-only blank', sheet => {
        sheet.cells = sheet.cells.filter(cell => cell.address !== 'B2');
        sheet.readOnlyRanges = [{ startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 }];
    }],
    ['hidden row', sheet => { sheet.layout.rowHeights = { 3: 0 }; }],
]) {
    test(`sort is unavailable when the selected data contains a ${restriction}`, async t => {
        const initial = scores();
        modify(initial.sheets[0]);
        const workbook = await openWorkbook(t, initial);
        workbook.select(restriction === 'hidden row' ? 'B2:B4' : 'B1:B3');
        assert.equal(workbook.element('sort-ascending').disabled, true);
        assert.equal(workbook.element('sort-descending').disabled, true);
        assert.equal(workbook.element('sort-dialog').open, false);
    });
}

test('sort allows a locked first row to be excluded as a header', async t => {
    const initial = scores();
    const label = initial.sheets[0].cells.find(cell => cell.address === 'B1');
    label.readOnly = true;
    label.formula = '="Score"';
    const workbook = await openWorkbook(t, initial);
    workbook.select('B1:B3');
    const sort = workbook.element('sort-ascending');
    const apply = workbook.element('sort-apply');
    assert.equal(sort.disabled, false);
    sort.click();
    assert.equal(workbook.element('sort-dialog').open, true);
    assert.equal(apply.disabled, true);
    assert.match(workbook.element('sort-message').textContent, /B1 is read-only/);
    workbook.element('sort-header').click();
    assert.equal(apply.disabled, false);
    workbook.element('sort-form').requestSubmit(apply);
    assert.equal(workbook.element('cell-B2').textContent, '10');
    assert.equal(workbook.element('cell-B3').textContent, '20');
});

for (const [restriction, modify, message] of [
    ['formula', sheet => { sheet.cells.find(cell => cell.address === 'A2').formula = '=1+2'; }, /A2 contains a formula/],
    ['read-only', sheet => { sheet.cells.find(cell => cell.address === 'A2').readOnly = true; }, /A2 is read-only/],
    ['hidden column', sheet => { sheet.layout.columnWidths = { 1: 0 }; }, /Column A is hidden/],
    ['merge', sheet => { sheet.layout.merges = [{ startRow: 2, startColumn: 1, endRow: 3, endColumn: 1 }]; }, /contains merged cells/],
]) {
    test(`expanded sort leaves a range with a ${restriction} untouched`, async t => {
        const initial = scores();
        modify(initial.sheets[0]);
        const workbook = await openWorkbook(t, initial);
        workbook.select('B2:B3');
        workbook.element('sort-ascending').click();
        assert.equal(workbook.element('sort-apply').disabled, true);
        assert.match(workbook.element('sort-message').textContent, message);
        const dialog = workbook.element('sort-dialog');
        dialog.querySelector('[value="selection"]').click();
        assert.equal(workbook.element('sort-apply').disabled, false);
        dialog.querySelector('[value="expanded"]').click();
        assert.equal(workbook.element('sort-apply').disabled, true);
        assert.equal(workbook.element('cell-B2').textContent, '20');
        assert.equal(workbook.element('undo').disabled, true);
        workbook.element('sort-cancel').click();
        assert.equal(workbook.requests.length, 1);
    });
}
