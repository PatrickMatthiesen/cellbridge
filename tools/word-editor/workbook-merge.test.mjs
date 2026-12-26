import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertNotSameNode, assertSameNode, cleanupAfterTest } from './test-assets.mjs';
import {
    cell, sheet, view, conflict, offline, base, internalLink, mouse, openWorkbook,
    openWorkbookWithResponder, clipboardEvent,
} from './workbook-merge.fixture.mjs';

test('clicking a merged hyperlink or pressing Enter selects and reveals its destination', async t => {
    const original = view(1, [
        sheet('Atlas', [cell('B2', 'Field log', { readOnly: true })], { layout: {
            merges: [{ startRow: 2, startColumn: 2, endRow: 2, endColumn: 4 }],
            internalLinks: [internalLink('B2', 'Field log', 'DX10000')],
        } }),
        sheet('Field log', [], { readOnly: true, layout: { internalLinks: [internalLink('DX10000', 'Field log', 'C4')] } }),
    ], { canEdit: false, canWrite: false });
    const editor = await openWorkbookWithResponder(t, original, () => undefined, { initialStatus: 'View only' });
    const grid = editor.element('grid');
    const source = editor.element('cell-B2');
    assert.equal(source.getAttribute('aria-readonly'), 'true');
    assert.equal(source.getAttribute('aria-keyshortcuts'), 'Enter');
    assert.equal(source.title, 'Go to Field log!DX10000');
    assertNoNode(source.querySelector('[href]'));
    mouse(source, 'mousedown');
    mouse(source, 'mouseup');
    mouse(source, 'click');
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Field log');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-DX10000');
    assertSameNode(grid.ownerDocument.activeElement, grid);
    assert.ok(grid.scrollLeft > 0 && grid.scrollTop > 0);

    assert.equal(editor.shortcut('Enter', {}), true);
    assert.equal(editor.element('address').value, 'C4');
    assert.deepEqual(editor.methods(), ['GET']);
});

test('link gestures preserve range selection and ignore unavailable destinations', async t => {
    const original = view(1, [
        sheet('Atlas', [cell('A1', 'Link', { readOnly: true })], { layout: { internalLinks: [
            internalLink('A1', 'Field log', 'A1'), internalLink('A2', 'Hidden sheet', 'A1'),
            internalLink('A3', 'Field log', 'A10001'), internalLink('A4', 'Field log', 'A2'),
            internalLink('A5', 'https://untrusted.example', 'A1'),
        ] } }),
        sheet('Field log', [], { layout: { rowHeights: { 2: 0 } } }),
    ]);
    const editor = await openWorkbook(t, original);
    const grid = editor.element('grid');
    const source = editor.element('cell-A1');
    for (const cellAddress of ['A2', 'A3', 'A4', 'A5'])
        assert.equal(editor.element('cell-' + cellAddress).classList.contains('internal-link'), false);

    mouse(source, 'mousedown', { shiftKey: true });
    mouse(source, 'mouseup', { shiftKey: true });
    mouse(source, 'click', { shiftKey: true });
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Atlas');

    mouse(source, 'mousedown');
    mouse(editor.element('cell-B1'), 'mousemove', { buttons: 1 });
    mouse(source, 'mouseup');
    mouse(source, 'click');
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Atlas');
    assert.equal(editor.element('address').value, 'A1:B1');
    editor.shortcut('Enter', {});
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Atlas');
});

test('link activation keeps an invalid draft open and commits a valid draft before navigation', async t => {
    const original = view(1, [
        sheet('Atlas', [cell('A1', 'Link', { readOnly: true }), cell('B1', '2')], { layout: {
            internalLinks: [internalLink('A1', 'Field log', 'A1')],
            validations: [{ ranges: [{ startRow: 1, startColumn: 2, endRow: 1, endColumn: 2 }],
                minimum: 0, maximum: 3, allowBlank: false }],
        } }),
        sheet('Field log', []),
    ]);
    const editor = await openWorkbook(t, original);
    const clickLink = () => {
        const source = editor.element('cell-A1');
        mouse(source, 'mousedown');
        mouse(source, 'mouseup');
        mouse(source, 'click');
    };
    editor.edit('B1', '9', { draft: true });
    clickLink();
    assert.equal(editor.element('grid').getAttribute('aria-label'), 'Worksheet Atlas');
    assert.equal(editor.value.value, '9');
    assert.match(editor.notice(), /Enter a whole number between 0 and 3/);

    editor.edit('B1', '3', { draft: true });
    clickLink();
    assert.equal(editor.element('grid').getAttribute('aria-label'), 'Worksheet Field log');
    assert.equal(editor.status(), 'Unsaved changes');
    editor.switchSheet('Atlas');
    assert.equal(editor.element('cell-B1').textContent, '3');
});

test('literal-choice dropdowns and bounded decimal inputs preserve numeric display and reject invalid edits', async t => {
    const range = (row, column) => [{ startRow: row, endRow: row, startColumn: column, endColumn: column }];
    const layout = { validations: [
        { ranges: range(2, 2), choices: ['0', '10', '14'], literalList: true, allowBlank: true },
        { ranges: range(8, 4), choices: ['NONE', 'ARTISAN'], literalList: true, allowBlank: false },
        { ranges: range(8, 5), decimal: true, minimum: 0, maximum: 0.99, allowBlank: false },
    ] };
    const cells = (number, profession, decimal) => [
        cell('B2', number, { rawType: 'number', format: { numberFormat: 'number' } }),
        cell('D8', profession),
        cell('E8', decimal, { rawType: 'number', format: { numberFormat: 'percent' } }),
    ];
    const editor = await openWorkbook(t,
        view(1, [sheet('Inputs', cells('10.0', 'NONE', '0.5'), { layout })]),
        view(2, [sheet('Inputs', cells('14', 'ARTISAN', '0.625'), { layout })]));

    editor.select('A1');
    assert.equal(editor.value.readOnly, false);
    editor.select('B2');
    const choices = editor.element('cell-choices');
    assert.equal(choices.hidden, false);
    assert.equal(choices.value, '10');
    assert.deepEqual([...choices.options].map(option => option.value), ['', '0', '10', '14']);
    editor.choose('cell-choices', '14');
    assert.equal(editor.element('cell-B2').textContent, '14.00');
    editor.select('D8');
    assert.equal(choices.value, 'NONE');
    editor.choose('cell-choices', 'ARTISAN');
    assert.equal(editor.element('cell-D8').textContent, 'ARTISAN');

    editor.select('E8');
    assert.equal(editor.value.inputMode, 'decimal');
    assert.equal(choices.hidden, true);
    editor.edit('E8', '0.991');
    assert.match(editor.notice(), /Enter a number between 0 and 0\.99/);
    editor.save();
    assert.deepEqual(editor.methods(), ['GET']);
    editor.edit('E8', '0.625');
    assert.equal(editor.element('cell-E8').textContent, '62.50%');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Inputs', address: 'B2', value: '14' },
        { sheet: 'Inputs', address: 'D8', value: 'ARTISAN' },
        { sheet: 'Inputs', address: 'E8', value: '0.625' },
    ]);
});

function requiredInputs(version, cells = []) {
    const range = column => [{ startRow: 8, endRow: 8, startColumn: column, endColumn: column }];
    const entries = new Map([cell('A1', 'before'), cell('E8', 'before'), ...cells].map(entry => [entry.address, entry]));
    return view(version, [sheet('Sheet1', [...entries.values()], { layout: { validations: [
        { ranges: [{ startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }],
            choices: ['before', 'older', 'unrelated', 'local'], allowBlank: false },
        { ranges: range(5), choices: ['before', 'mixed'], allowBlank: false },
        { ranges: range(6), minimum: 1, maximum: 9, allowBlank: false },
        { ranges: range(7), choices: ['active', 'inactive'], allowBlank: false },
        { ranges: range(8), minimum: 1, maximum: 9, allowBlank: false },
    ] } })]);
}

test('Undo restores required blanks and invalid typed originals locally without writing a patch', async t => {
    const editor = await openWorkbook(t, requiredInputs(1, [cell('G8', 'retired'), cell('H8', '2')]));
    const grid = editor.element('grid');
    editor.select('F8');
    assert.match(editor.element('cell-state').textContent, /Undo can restore the original value only before saving/);
    clipboardEvent(grid, 'paste', new Map([['text/plain', '3\tactive\t2']]));
    assert.equal(editor.status(), 'Unsaved changes');
    editor.shortcut('Delete', {});
    assert.match(editor.notice(), /F8: Enter a whole number/);
    editor.element('undo').click();
    assert.equal(editor.status(), 'Saved');
    for (const [address, value] of [['F8', ''], ['G8', 'retired'], ['H8', '2']]) {
        editor.select(address);
        assert.equal(editor.value.value, value);
    }
    editor.element('redo').click();
    assert.equal(editor.status(), 'Unsaved changes');
    editor.element('undo').click();
    await editor.advance(1500);
    assert.deepEqual(editor.methods(), ['GET']);
});

test('Undo can cancel an unsafe local edit during an unrelated save and retain its Redo', async t => {
    const post = Promise.withResolvers();
    const saved = requiredInputs(2, [cell('A1', 'unrelated')]);
    const editor = await openWorkbook(t, requiredInputs(1), () => post.promise);
    editor.edit('A1', 'unrelated');
    editor.autoSave();
    await setImmediate();
    editor.edit('F8', '3');
    assert.equal(editor.element('undo').disabled, false);
    editor.element('undo').click();
    assert.equal(editor.value.value, '');
    editor.element('redo').click();
    assert.equal(editor.value.value, '3');
    editor.element('undo').click();
    post.resolve(Response.json(saved));
    await setImmediate();
    assert.equal(editor.status(), 'Autosaved');
    assert.equal(editor.element('undo').disabled, false);
    assert.equal(editor.element('redo').disabled, false);
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: 'unrelated' }]);
    editor.element('undo').click();
    editor.select('A1');
    assert.equal(editor.value.value, 'before');
});

test('saving a mixed transaction blocks and prunes Undo at the invalid original, preserving newer history', async t => {
    const post = Promise.withResolvers();
    const number = value => cell('F8', value, { rawType: 'number' });
    const editor = await openWorkbook(t, requiredInputs(1), () => post.promise,
        requiredInputs(3, [cell('A1', 'older'), cell('E8', 'mixed'), number('4')]),
        requiredInputs(4, [cell('A1', 'older'), cell('E8', 'mixed'), number('3')]));
    editor.edit('A1', 'older');
    editor.select('E8');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'mixed\t3']]));
    editor.autoSave();
    await setImmediate();
    assert.equal(editor.element('undo').disabled, true);
    assert.match(editor.notice(), /Undo for F8 is unavailable while its edit is saving/);
    editor.shortcut('z');
    assert.equal(editor.value.value, 'mixed');
    editor.edit('F8', '4');
    editor.element('undo').click();
    assert.equal(editor.value.value, '3');
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('redo').disabled, false);
    editor.element('redo').click();
    editor.edit('F8', '5');
    editor.element('undo').click();
    post.resolve(Response.json(requiredInputs(2, [cell('A1', 'older'), cell('E8', 'mixed'), number('3')])));
    await setImmediate();
    assert.equal(editor.status(), 'Unsaved changes');
    assert.match(editor.notice(), /Undo history was shortened/);
    assert.equal(editor.element('undo').disabled, false);
    assert.equal(editor.element('redo').disabled, false);
    assert.equal(editor.value.value, '4');
    editor.save();
    await setImmediate();
    editor.element('undo').click();
    assert.equal(editor.value.value, '3');
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('redo').disabled, false);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests.slice(1).map(request => request.body.changes), [
        [{ sheet: 'Sheet1', address: 'A1', value: 'older' },
            { sheet: 'Sheet1', address: 'E8', value: 'mixed' },
            { sheet: 'Sheet1', address: 'F8', value: '3' }],
        [{ sheet: 'Sheet1', address: 'F8', value: '4' }],
        [{ sheet: 'Sheet1', address: 'F8', value: '3' }],
    ]);
});

test('a definite save rejection leaves Undo available for invalid original values', async t => {
    const editor = await openWorkbook(t, requiredInputs(1),
        () => Response.json({ error: 'Edit rejected.' }, { status: 400 }));
    editor.edit('F8', '3');
    editor.autoSave();
    await setImmediate();
    assert.equal(editor.status(), 'Save failed');
    assert.match(editor.notice(), /Edit rejected/);
    assert.equal(editor.element('undo').disabled, false);
    editor.element('undo').click();
    assert.equal(editor.value.value, '');
    assert.equal(editor.status(), 'Saved');
    await editor.advance(1500);
    assert.deepEqual(editor.methods(), ['GET', 'POST']);
});

test('an uncertain save keeps Undo blocked at the invalid original and preserves recovery', async t => {
    const editor = await openWorkbook(t, requiredInputs(1), offline);
    editor.edit('F8', '3');
    editor.autoSave();
    await setImmediate();
    assert.equal(editor.status(), 'Reload required');
    assert.match(editor.notice(), /may have saved your changes/);
    assert.equal(editor.element('undo').disabled, true);
    editor.shortcut('z');
    assert.equal(editor.value.value, '3');
    assert.deepEqual(editor.methods(), ['GET', 'POST']);
});

test('Undo during reconciliation omits an unsafe edit that the first save rejected', async t => {
    const reread = Promise.withResolvers();
    const editor = await openWorkbook(t, requiredInputs(1), conflict, () => reread.promise,
        requiredInputs(3, [cell('A1', 'local')]));
    editor.edit('A1', 'local');
    editor.edit('F8', '3');
    editor.autoSave();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    editor.element('undo').click();
    assert.equal(editor.value.value, '');
    reread.resolve(Response.json(requiredInputs(2)));
    await setImmediate();
    assert.deepEqual(editor.requests[3].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: 'local' }]);
    assert.equal(editor.status(), 'Autosaved');
    assert.equal(editor.element('undo').disabled, false);
    assert.equal(editor.element('redo').disabled, false);
});


test('selects and searches the expanded grid while keeping cells in the viewport', async t => {
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [
        cell('A1', 'near needle'), cell('BB5001', '5'), cell('DX10000', 'far needle'),
    ], { readOnlyRanges: [{ startRow: 9999, endRow: 9999, startColumn: 128, endColumn: 128 }] })]));
    const grid = editor.element('grid');
    const { defaultView: window } = grid.ownerDocument;
    const visibleCells = () => editor.element('rows').querySelectorAll('[role="gridcell"]').length;
    assert.equal(grid.getAttribute('aria-rowcount'), '10001');
    assert.equal(grid.getAttribute('aria-colcount'), '129');
    editor.shortcut('End', { ctrlKey: true, shiftKey: true });
    assert.equal(editor.element('address').value, 'A1:DX10000');
    assert.equal(editor.element('summary').textContent, 'Count: 3 · Sum: 5 · Average: 5');
    assert.equal(editor.element('cell-DX10000').getAttribute('aria-selected'), 'true');
    assert.ok(visibleCells() < 200);
    assertNoNode(editor.element('cell-A1'));
    assert.ok(grid.scrollLeft > 15000 && grid.scrollTop > 270000);

    editor.select('DY10000');
    assert.match(editor.notice(), /within A1:DX10000/);
    editor.select('DX10001');
    assert.match(editor.notice(), /within A1:DX10000/);
    editor.select('$DX$9999');
    assert.equal(editor.value.readOnly, true);
    editor.select('DX10000');
    assert.equal(editor.value.readOnly, false);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-DX10000');
    editor.element('find').click();
    const find = editor.element('find-text');
    find.value = 'needle';
    find.dispatchEvent(new window.Event('input'));
    assert.equal(editor.element('find-result').textContent, '2 of 2');
    editor.element('find-next').click();
    assert.equal(editor.element('address').value, 'A1');
    editor.element('find-previous').click();
    assert.equal(editor.element('address').value, 'DX10000');
    assert.equal(editor.element('cell-DX10000').classList.contains('match'), true);
    assert.ok(visibleCells() < 200);
});

function scrollGrid(grid, left, top = 0) {
    const { defaultView: window } = grid.ownerDocument;
    const frames = [];
    window.requestAnimationFrame = callback => frames.push(callback);
    grid.scrollLeft = left;
    grid.scrollTop = top;
    grid.dispatchEvent(new window.Event('scroll'));
    frames.shift()();
}

test('horizontal scrolling retains overlapping cells and merges, with one grid ID per address', async t => {
    const layout = { frozenRows: 1, frozenColumns: 1,
        merges: [{ startRow: 2, endRow: 4, startColumn: 3, endColumn: 5 }] };
    const { element } = await openWorkbook(t, view(1, [sheet('Data', [cell('C2', 'merged')], { layout })]));
    const grid = element('grid');
    const pinned = element('cell-A1');
    const retained = element('cell-H5');
    const label = retained.firstElementChild;
    const merged = element('cell-C2');
    scrollGrid(grid, 64);
    scrollGrid(grid, 128);
    assertNoNode(element('cell-B1'));
    assertSameNode(element('cell-H5'), retained);
    assertSameNode(retained.firstElementChild, label);
    scrollGrid(grid, 256);
    assertSameNode(element('cell-C2'), merged);
    assertNoNode(element('cell-E4'));
    scrollGrid(grid, 800);
    assertNoNode(element('cell-C2'));
    assertSameNode(element('cell-A1'), pinned);
    scrollGrid(grid, 0);
    assertNoNode(element('cell-E4'));
    const ids = [...grid.querySelectorAll('[role=gridcell]')].map(node => node.id);
    assert.equal(new Set(ids).size, ids.length);
});

test('frozen panes follow hidden dimensions, navigation, zoom and sheet switches', async t => {
    const layout = { frozenRows: 2, frozenColumns: 2, rowHeights: { 2: 0 }, columnWidths: { 2: 0 } };
    const editor = await openWorkbook(t, view(1, [
        sheet('Data', [cell('A1', 'origin')], { layout }), sheet('Other', []),
    ]));
    const { element } = editor;
    const grid = element('grid');
    const selection = element('selection').style;
    const origin = element('cell-A1');
    editor.select('DX10000');
    assertSameNode(element('cell-A1'), origin);
    assert.ok(element('cell-A10000').matches('.frozen-column'));
    assert.ok(element('cell-DX1').closest('.frozen-row'));
    assertNoNode(element('cell-DX2'));
    assertNoNode(element('cell-B1'));
    const scroll = [grid.scrollLeft, grid.scrollTop];
    editor.select('A1');
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], scroll);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A1');
    assert.equal(parseFloat(selection.left) - grid.scrollLeft, 46);
    assert.equal(parseFloat(selection.top) - grid.scrollTop, 28);
    editor.shortcut('ArrowRight', {});
    assert.equal(element('address').value, 'C1');
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], [0, scroll[1]]);
    editor.shortcut('ArrowDown', {});
    assert.equal(element('address').value, 'C3');
    assert.equal(grid.scrollTop, 0);
    element('zoom-in').click();
    assert.equal(selection.top, '53px');
    assert.equal(selection.left, '116px');
    editor.switchSheet('Other');
    assertNoNode(grid.querySelector('.frozen-row, .frozen-column'));
});

test('a freeze near the grid limit leaves the last cell reachable with bounded DOM size', async t => {
    const layout = { frozenRows: 9999, frozenColumns: 127 };
    const editor = await openWorkbook(t, view(1, [sheet('Data', [], { layout })]));
    editor.select('DX10000');
    const grid = editor.element('grid');
    assert.ok(grid.querySelectorAll('[role=gridcell]').length < 300);
    assert.ok(editor.element('cell-A1').matches('.frozen-row > .frozen-column'));
    assert.ok(editor.element('cell-DX10000').matches('.active'));
    assertNoNode(editor.element('cell-B5000'));
});

test('a merged anchor crossing both pane boundaries contracts with the selection on scroll', async t => {
    const layout = { frozenRows: 1, frozenColumns: 1,
        merges: [{ startRow: 1, startColumn: 1, endRow: 3, endColumn: 3 }] };
    const { element } = await openWorkbook(t, view(1, [sheet('Data', [cell('A1', 'merged')], { layout })]));
    const grid = element('grid');
    const anchor = element('cell-A1');
    scrollGrid(grid, 100, 500);
    assertSameNode(element('cell-A1'), anchor);
    for (const { style } of [anchor, element('selection')]) {
        assert.equal(style.width, '92px');
        assert.equal(style.height, '20px');
    }
});

test('retains the anchor of a sheet-sized merge at the far scroll position', async t => {
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [cell('A1', 'merged')], { layout: {
        merges: [{ startRow: 1, startColumn: 1, endRow: 10000, endColumn: 128 }],
    } })]));
    const grid = editor.element('grid');
    const { defaultView: window } = grid.ownerDocument;
    const frames = [];
    window.requestAnimationFrame = callback => frames.push(callback);
    grid.scrollLeft = 7000;
    grid.scrollTop = 100000;
    grid.dispatchEvent(new window.Event('scroll'));
    assert.equal(frames.length, 1);
    frames[0]();
    assert.equal(editor.element('rows').querySelectorAll('[role="gridcell"]').length, 1);
    assert.equal(editor.element('cell-A1').getAttribute('aria-rowspan'), '10000');
    assert.equal(editor.element('cell-A1').getAttribute('aria-colspan'), '128');
    editor.select('DX10000');
    assert.equal(editor.element('address').value, 'A1');
});

test('clearing the full grid saves only its populated editable cells', async t => {
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'near'), cell('BB5001', 'keep', { readOnly: true }), cell('DX10000', 'far'),
    ])]);
    const updated = view(2, [sheet('Sheet1', [cell('BB5001', 'keep', { readOnly: true })])]);
    const editor = await openWorkbook(t, original, updated);
    editor.select('A1:DX10000');
    editor.shortcut('Delete', {});
    assert.equal(editor.notice(), 'Skipped 1 read-only cell.');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '' },
        { sheet: 'Sheet1', address: 'DX10000', value: '' },
    ]);
});

test('arrow navigation writes selection only to the cells that change', async t => {
    const editor = await openWorkbook(t, base);
    const rows = editor.element('rows');
    const grid = editor.element('grid');
    const { MutationObserver } = grid.ownerDocument.defaultView;
    const observer = new MutationObserver(() => {});
    cleanupAfterTest(t, () => observer.disconnect());
    observer.observe(rows, { subtree: true, attributes: true, attributeFilter: ['aria-selected'] });
    const query = t.mock.method(rows, 'querySelectorAll');
    const changed = () => observer.takeRecords().map(record => record.target.id).sort();

    editor.shortcut('ArrowRight', {});
    assert.deepEqual(changed(), ['cell-A1', 'cell-B1']);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-B1');
    assert.equal(editor.element('cell-A1').classList.contains('active'), false);
    assert.equal(editor.element('cell-B1').classList.contains('active'), true);

    editor.shortcut('ArrowRight', { shiftKey: true });
    assert.deepEqual(changed(), ['cell-C1']);
    assert.equal(editor.element('address').value, 'B1:C1');
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'true');
    editor.shortcut('ArrowLeft', { shiftKey: true });
    assert.deepEqual(changed(), ['cell-C1']);
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'false');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-B1');
    assert.equal(query.mock.callCount(), 0);
});

test('vertical scrolling retains rows, pending formatting, and merged anchors with find highlights', async t => {
    const initial = view(1, [
        sheet('Sheet1', [cell('A1', 'needle anchor'), cell('C8', 'needle retained'), cell('C19', 'needle incoming')], {
            layout: {
                rowHeights: { 2: 0 }, columnWidths: { 2: 0 },
                merges: [{ startRow: 1, startColumn: 1, endRow: 8, endColumn: 2 }],
            },
        }),
        sheet('Sheet2', [cell('C8', 'other sheet')]),
    ]);
    const editor = await openWorkbook(t, initial);
    const grid = editor.element('grid');
    const rows = editor.element('rows');
    const { defaultView: window } = grid.ownerDocument;
    const frames = [];
    window.requestAnimationFrame = callback => frames.push(callback);
    function scroll(top) {
        grid.scrollTop = top;
        grid.dispatchEvent(new window.Event('scroll'));
        grid.dispatchEvent(new window.Event('scroll'));
        assert.equal(frames.length, 1);
        frames.shift()();
    }

    editor.shortcut('ArrowRight', {});
    assert.equal(editor.element('address').value, 'C1');
    editor.shortcut('ArrowDown', {});
    assert.equal(editor.element('address').value, 'C3');
    editor.select('C8');
    editor.element('bold').click();
    editor.select('A1');
    editor.element('find').click();
    const find = editor.element('find-text');
    find.value = 'needle';
    find.dispatchEvent(new window.Event('input'));

    const anchor = editor.element('cell-A1');
    const retained = editor.element('cell-C8');
    const retainedRow = retained.parentElement;
    assert.equal(anchor.getAttribute('aria-rowspan'), '8');
    assert.equal(anchor.getAttribute('aria-colspan'), '2');
    assertNoNode(editor.element('cell-C19'));
    assertNoNode(editor.element('cell-C2'));
    assertNoNode(editor.element('cell-B9'));

    scroll(100);
    assertNoNode(editor.element('cell-C1'));
    assertSameNode(editor.element('cell-A1'), anchor);
    assertSameNode(editor.element('cell-C8'), retained);
    assertSameNode(retained.parentElement, retainedRow);
    assert.equal(retained.style.fontWeight, 'bold');
    assert.equal(retained.classList.contains('match'), true);
    assert.equal(editor.element('cell-C19').classList.contains('match'), true);
    assert.equal(anchor.classList.contains('match'), true);
    assert.equal(anchor.getAttribute('aria-selected'), 'true');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A1');
    const rowIndices = [...rows.children].map(row => Number(row.getAttribute('aria-rowindex')));
    assert.deepEqual(rowIndices, rowIndices.toSorted((first, second) => first - second));

    scroll(260);
    assertNoNode(editor.element('cell-A1'));
    assert.equal(grid.hasAttribute('aria-activedescendant'), false);
    scroll(0);
    assert.equal(editor.element('cell-A1').classList.contains('active'), true);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A1');
    assert.equal(editor.element('cell-C8').style.fontWeight, 'bold');

    editor.switchSheet('Sheet2');
    assert.equal(editor.element('cell-C8').textContent, 'other sheet');
    assert.equal(editor.element('cell-C8').classList.contains('match'), false);
    editor.switchSheet('Sheet1');
    assert.equal(editor.element('cell-C8').textContent, 'needle retained');
    assert.equal(editor.element('cell-C8').style.fontWeight, 'bold');
    assert.equal(editor.element('cell-C8').classList.contains('match'), true);
    editor.element('find').click();
    assert.equal(editor.element('cell-A1').classList.contains('match'), false);
    assert.equal(editor.element('cell-C8').classList.contains('match'), false);
    assert.equal(editor.element('cell-A1').classList.contains('active'), true);
});

test('the name box computes range details once and preserves mixed precision within a shared format', async t => {
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [
        cell('A1', '1', { rawType: 'number' }), cell('B1', '0.5', { rawType: 'number' }),
    ])]));
    const writes = t.mock.method(editor.element('bold'), 'setAttribute');
    editor.select('b1:a1');
    assert.equal(editor.element('address').value, 'A1:B1');
    assert.match(editor.element('decrease-decimal').title, /Mixed decimal places/);
    assert.equal(editor.element('summary').textContent, 'Count: 2 · Sum: 1.5 · Average: 0.75');
    assert.equal(writes.mock.callCount(), 1);
});

test('drag updates selection immediately and computes range details once on mouseup outside the grid', async t => {
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [
        cell('A1', '1', { format: { bold: true } }), cell('B1', '2'), cell('C2', '3'),
    ])]));
    const bold = editor.element('bold');
    const writes = t.mock.method(bold, 'setAttribute');
    const start = editor.element('cell-A1');
    const last = editor.element('cell-C2');
    mouse(start, 'mousedown');
    mouse(editor.element('cell-B1'), 'mousemove', { buttons: 1 });
    mouse(last, 'mousemove', { buttons: 1 });
    assert.equal(editor.element('address').value, 'A1:C2');
    assert.equal(last.getAttribute('aria-selected'), 'true');
    assert.equal(editor.element('summary').textContent, '');
    assert.equal(writes.mock.callCount(), 0);

    mouse(start.ownerDocument.body, 'mouseup');
    assert.equal(editor.element('summary').textContent, 'Count: 3 · Sum: 6 · Average: 2');
    assert.equal(bold.getAttribute('aria-pressed'), 'mixed');
    assert.equal(writes.mock.callCount(), 1);
    mouse(editor.element('cell-D3'), 'mousemove', { buttons: 1 });
    assert.equal(editor.element('address').value, 'A1:C2');
});

test('custom numeric formatting and font family strings are reused when rows are recreated', async t => {
    const format = { numberFormat: 'custom' };
    const initial = view(1, [sheet('Sheet1', [
        cell('A1', '1234.5', { rawType: 'number', format }),
        cell('A2', '42', { rawType: 'number', format }),
        cell('B1', '0.125', { rawType: 'number', format, appearanceId: 1 }),
    ], { layout: { appearances: [
        { fontName: 'Cambria', numberCode: '#,##0.000" kg"' },
        { fontName: 'Consolas', numberCode: '0.0%' },
    ] } })]);
    let numberFormatCount = 0;
    const escapedFonts = [];
    const editor = await openWorkbookWithResponder(t, initial, () => undefined, {
        configureWindow(window) {
            window.Intl.NumberFormat = class extends window.Intl.NumberFormat {
                constructor(...args) {
                    super(...args);
                    numberFormatCount++;
                }
            };
            window.CSS = { escape(name) { escapedFonts.push(name); return name; } };
        },
    });
    const firstCell = editor.element('cell-A1');
    editor.select('A500');
    assertNoNode(editor.element('cell-A1'));
    editor.select('A1');
    assertNotSameNode(editor.element('cell-A1'), firstCell);
    assert.equal(editor.element('cell-A1').textContent, '1,234.500 kg');
    assert.equal(editor.element('cell-A2').textContent, '42.000 kg');
    assert.equal(editor.element('cell-B1').textContent, '12.5%');
    assert.equal(editor.element('cell-A1').style.fontFamily, 'Cambria, serif');
    assert.equal(editor.element('cell-B1').style.fontFamily, 'Consolas, monospace');
    assert.equal(numberFormatCount, 2);
    assert.deepEqual(escapedFonts, ['Cambria', 'Consolas']);
});

test('sectioned custom number formats display grouped amounts, percentages and formula results', async t => {
    const format = { numberFormat: 'custom' };
    const examples = [
        ['A1', '71.09999999999999', '71.10', 0, '=SUM(71,0.1)'],
        ['A2', '-1234.567', '(1,234.57)', 0],
        ['A3', '-0', '0.00', 0],
        ['A4', '-2.125', '(2.13)', 0],
        ['B1', '0.125', '12.5%', 1],
        ['B2', '-0.125', '(12.5%)', 1],
        ['B3', '0', '0.0%', 1],
        ['C1', '1234.5', '1,235', 2],
        ['C2', '-1234.5', '(1,235)', 2],
        ['C3', '0', '0', 2],
        ['D1', '121.5333333333333', '121.5', 3, '=364.6/3'],
        ['D2', '-1234.56', '(1,234.6)', 3],
        ['D3', '0', '0.0', 3],
    ];
    const cells = examples.map(([address, raw, , appearanceId, formula]) => cell(address, raw, {
        rawType: formula ? 'formula' : 'number', format, appearanceId,
        ...(formula && { formula, calculated: true, resultType: 'number' }),
    }));
    cells.push(cell('E1', '71.09999999999999', { format, appearanceId: 0 }));
    const layout = {
        appearances: [
            '#,##0.00;[Red](#,##0.00);0.00',
            '0.0%;[Red](0.0%);0.0%',
            '#,##0;[Red](#,##0);0',
            '#,##0.0;[Red](#,##0.0);0.0',
        ].map(numberCode => ({ numberCode })),
        conditionalFormats: [{
            range: { startRow: 2, startColumn: 1, endRow: 2, endColumn: 1 },
            priority: 1, comparison: { operator: 'greaterThan', first: -1234.568 }, color: '#123456',
        }],
    };
    const original = view(1, [sheet('Sheet1', cells, { layout })]);
    const rawEdit = '-8.759999999';
    const savedCells = cells.map(entry => entry.address === 'A4' ? { ...entry, value: rawEdit } : entry);
    const editor = await openWorkbook(t, original, view(2, [sheet('Sheet1', savedCells, { layout })]));
    const gridCell = address => editor.element('cell-' + address);
    for (const [address, raw, expected, , formula] of examples) {
        assert.equal(gridCell(address).textContent, expected, address);
        editor.select(address);
        assert.equal(editor.value.value, formula ?? raw, address);
    }
    assert.equal(gridCell('E1').textContent, '71.09999999999999');
    const labelColor = address => gridCell(address).firstElementChild.style.color;
    assert.equal(labelColor('A2'), 'var(--conditional-color, #ff0000)');
    assert.equal(gridCell('A2').style.getPropertyValue('--conditional-color'), '#123456');
    assert.equal(labelColor('A4'), 'var(--conditional-color, #ff0000)');
    assert.equal(gridCell('A4').style.getPropertyValue('--conditional-color'), '');
    assert.equal(labelColor('A3'), '');

    editor.select('A1:A2');
    assert.equal(editor.element('summary').textContent, 'Count: 2 · Sum: -1163.467 · Average: -581.7335');
    editor.element('find').click();
    const find = editor.element('find-text');
    const { Event } = find.ownerDocument.defaultView;
    for (const [query, address, count] of [['71.10', 'A1', 1], ['(1,234.57)', 'A2', 1], ['71.09999999999999', 'A1', 2]]) {
        editor.select(address);
        find.value = query;
        find.dispatchEvent(new Event('input'));
        assert.equal(editor.element('address').value, address);
        assert.equal(editor.element('find-result').textContent, '1 of ' + count);
    }
    editor.element('find-close').click();

    editor.edit('A4', '0.125');
    assert.equal(gridCell('A4').textContent, '0.13');
    assert.equal(labelColor('A4'), '');
    editor.edit('A4', rawEdit);
    assert.equal(gridCell('A4').textContent, '(8.76)');
    assert.equal(labelColor('A4'), 'var(--conditional-color, #ff0000)');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A4', value: rawEdit }]);
    assert.equal(editor.status(), 'Saved');
});

test('sectioned custom number formats fall back for unsupported codes as a whole', async t => {
    const formats = [
        ['0.0;[Red](0.00);0.000', '0', '0.000'],
        ['0.0;(0.00)', '-1.234', '(1.23)'],
        ['0.0" ; kg"', '-1.234', '-1.2 ; kg'],
        ['0.0;[Red][<0](0.0);0.0', '1.234', '1.234'],
        ['0.0;[Blue](0.0);0.0', '-1.234', '-1.234'],
        ['0.0;[Red](0.0);[Red]0.0', '-1.234', '-1.234'],
        ['0.0" ; kg";[Red](0.0);0.0', '1.234', '1.234'],
        ['0.0\\;0.0;0.0', '1.234', '1.234'],
        ['0.0;[Red](0.0);0.0;@', '-1.234', '-1.234'],
        [123, '-1.234', '-1.234'],
    ];
    const cells = formats.map(([, raw], index) => cell('A' + (index + 1), raw, {
        rawType: 'number', appearanceId: index, format: { numberFormat: 'custom' },
    }));
    const layout = { appearances: formats.map(([numberCode]) => ({ numberCode })) };
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', cells, { layout })]));
    for (const [index, [code, , expected]] of formats.entries()) {
        const label = editor.element('cell-A' + (index + 1)).firstElementChild;
        assert.equal(label.textContent, expected, code);
        assert.equal(label.style.color, '', code);
    }
});

test('a disjoint conflict retries one atomic multi-sheet batch and renders fresh server cells', async t => {
    const original = view(1, [
        sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'before')]),
        sheet('Sheet2', [cell('B1', '2', { rawType: 'formula', formula: '=C1', calculated: true })]),
    ]);
    const latest = view(2, [
        sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'peer')]),
        sheet('Sheet2', [cell('B1', '3', { rawType: 'formula', formula: '=C1', calculated: true }), cell('C1', '3')]),
    ]);
    const merged = view(3, [
        sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'peer'), cell('C1', 'new')]),
        sheet('Sheet2', [cell('B1', '4', { rawType: 'formula', formula: '=C1+1', calculated: true }), cell('C1', '3')]),
    ]);
    const editor = await openWorkbook(t, original, conflict, latest, merged);
    editor.edit('A1', 'local');
    editor.edit('C1', 'new');
    editor.switchSheet('Sheet2');
    editor.edit('B1', '=C1+1');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    const changes = [
        { sheet: 'Sheet1', address: 'A1', value: 'local' },
        { sheet: 'Sheet1', address: 'C1', value: 'new' },
        { sheet: 'Sheet2', address: 'B1', value: '=C1+1', formula: true },
    ];
    assert.deepEqual(editor.requests[1], { method: 'POST', token: 'token-1', body: { version: 'v1', changes } });
    assert.deepEqual(editor.requests[3], { method: 'POST', token: 'token-2', body: { version: 'v2', changes } });
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.value.value, '=C1+1');
    assert.equal(editor.element('cell-B1').textContent, '4');
    editor.switchSheet('Sheet1');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
    assert.equal(editor.element('cell-C1').textContent, 'new');
});
