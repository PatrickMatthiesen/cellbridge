import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertNotSameNode, assertSameNode } from './test-assets.mjs';
import {
    id, cell, sheet, view, conflict, offline, base, fresh, saved, internalLink, mouse, openWorkbook,
    openWorkbookWithResponder, target, range, formulaCell, clipboardEvent,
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
    t.after(() => observer.disconnect());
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


test('table inputs reject a formula draft and accept numbers and quoted clipboard text', async t => {
    const tableInputs = [{ startRow: 2, startColumn: 2, endRow: 3, endColumn: 2 }];
    const original = view(1, [sheet('Sheet1', [cell('B2', 'before')], { layout: { tableInputs } })]);
    const editor = await openWorkbook(t, original, original);
    editor.edit('B2', '=1+2');
    assert.match(editor.notice(), /B2: Enter a value/);
    assert.equal(editor.element('cell-B2').textContent, 'before');
    await editor.advance(200);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET']);

    const { KeyboardEvent } = editor.value.ownerDocument.defaultView;
    editor.value.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.status(), 'Saved');
    editor.edit('B2', '7');
    editor.select('B3');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', '"=1+2"']]));
    editor.edit('C2', '=1+2');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'B2', value: '7' },
        { sheet: 'Sheet1', address: 'B3', value: '=1+2' },
        { sheet: 'Sheet1', address: 'C2', value: '=1+2', formula: true },
    ]);
});

test('table formula preflight leaves both fill and internal paste batches untouched', async t => {
    const tableInputs = [{ startRow: 2, startColumn: 2, endRow: 3, endColumn: 2 }];
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'source'), { ...formulaCell('=A5'), address: 'B1' }, cell('A2', 'keep'), cell('B2', 'keep'),
    ], { layout: { tableInputs } })]);
    const editor = await openWorkbook(t, original);
    const assertUntouched = () => {
        assert.match(editor.notice(), /B2: Enter a value/);
        assert.equal(editor.element('cell-A2').textContent, 'keep');
        assert.equal(editor.element('cell-B2').textContent, 'keep');
        assert.equal(editor.element('undo').disabled, true);
        assert.equal(editor.status(), 'Saved');
    };

    editor.select('A1:B2');
    editor.element('fill-down').click();
    assertUntouched();

    editor.select('A1:B1');
    const grid = editor.element('grid');
    const copied = clipboardEvent(grid, 'copy');
    editor.select('A2');
    clipboardEvent(grid, 'paste', copied);
    assertUntouched();
    await editor.advance(200);
    assert.deepEqual(editor.methods(), ['GET']);
});

test('fill and history retain text and numbers with identical spelling after autosave reconciliation', async t => {
    const sources = [cell('A1', '12.0'), cell('B1', '1E5')];
    const peer = cell('C1', 'peer change');
    const numeric = (value) => cell('A2', value, { rawType: 'number' });
    const original = view(1, [sheet('Sheet1', [...sources, numeric('12.0')])]);
    const fresh = view(2, [sheet('Sheet1', [...sources, numeric('12.0'), peer])]);
    const filled = [cell('A2', '12.0'), cell('B2', '1E5')];
    const saved = view(3, [sheet('Sheet1', [...sources, ...filled, peer])]);
    const undone = view(4, [sheet('Sheet1', [...sources, numeric('12.0'), peer])]);
    const redone = view(5, [sheet('Sheet1', [...sources, ...filled, peer])]);
    const editor = await openWorkbook(t, original, conflict, fresh, saved, undone, redone);
    editor.select('A1:B2');
    editor.element('fill-down').click();
    await editor.advance(1500);
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    const textChanges = [
        { sheet: 'Sheet1', address: 'A2', value: '12.0', literalType: 'string' },
        { sheet: 'Sheet1', address: 'B2', value: '1E5', literalType: 'string' },
    ];
    assert.deepEqual(editor.requests[1].body.changes, textChanges);
    assert.deepEqual(editor.requests[3].body.changes, textChanges);

    editor.element('undo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[4].body.changes, [
        { sheet: 'Sheet1', address: 'A2', value: '12.0', literalType: 'number' },
        { sheet: 'Sheet1', address: 'B2', value: '' },
    ]);

    editor.element('redo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[5].body.changes, textChanges);
    assert.equal(editor.element('cell-C1').textContent, peer.value);
});

test('typing with and without a leading apostrophe switches the type of the same value', async t => {
    const initial = view(1, [sheet('Sheet1', [cell('A1', '12.0', { rawType: 'number' })])]);
    const saved = view(2, [sheet('Sheet1', [cell('A1', '12.0')])]);
    const number = view(3, [sheet('Sheet1', [cell('A1', '12', { rawType: 'number' })])]);
    const editor = await openWorkbook(t, initial, saved, number);
    editor.edit('A1', "'12.0");
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: '12.0', literalType: 'string' }]);

    editor.edit('A1', '12.0');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: '12.0' }]);
});

test('typed numeric text saves exact digits and leaves pasted and existing apostrophes literal', async t => {
    const longId = '1234567890123456789012345678901234567890';
    const original = view(1, [sheet('Sheet1', [cell('A1', "'00"), cell('A2', "'123")])]);
    const editor = await openWorkbook(t, original, original);
    const { value } = editor;
    const { InputEvent } = value.ownerDocument.defaultView;
    value.focus();
    value.blur();
    editor.select('A2');
    value.focus();
    value.blur();
    editor.edit('A1', "'0012");
    editor.edit('B1', "'0012");
    editor.edit('C1', "'" + longId);
    editor.edit('D1', "'123");
    editor.select('E1');
    value.focus();
    value.value = "'0012";
    value.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertFromPaste' }));
    value.blur();
    editor.select('F1');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', "'0012"]]));
    editor.edit('G1', '=1+2');

    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: "'0012" },
        { sheet: 'Sheet1', address: 'B1', value: '0012', literalType: 'string' },
        { sheet: 'Sheet1', address: 'C1', value: longId, literalType: 'string' },
        { sheet: 'Sheet1', address: 'D1', value: '123', literalType: 'string' },
        { sheet: 'Sheet1', address: 'E1', value: "'0012" },
        { sheet: 'Sheet1', address: 'F1', value: "'0012" },
        { sheet: 'Sheet1', address: 'G1', value: '=1+2', formula: true },
    ]);
});

test('workbook recovery identifies numeric text, numbers, empty text, and blank cells', async t => {
    const otherCells = [cell('B1', ''), cell('D1', 'ordinary text')];
    const initial = view(1, [sheet('Sheet1', [cell('A1', '123'), ...otherCells])]);
    const latest = view(2, [sheet('Sheet1', [cell('A1', '123', { rawType: 'number' }), ...otherCells])]);
    const editor = await openWorkbookWithResponder(t, initial, (_, index) => [conflict, latest][index - 1], {
        configureWindow(window) {
            window.HTMLDialogElement.prototype.showModal = function () { this.setAttribute('open', ''); };
        },
    });
    editor.select('A1:D1');
    editor.element('bold').click();
    editor.save();
    await setImmediate();

    const { ownerDocument } = editor.value;
    ownerDocument.querySelector('.editor-recovery-action button').click();
    const [local, comparison] = editor.element('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /A1\nText: 123\nTo enter as text, type: '123\nFormat: bold/);
    assert.match(comparison.value, /A1\nNumber: 123\nFormat: regular weight/);
    assert.match(local.value, /B1\nEmpty text/);
    assert.match(local.value, /C1\nBlank cell/);
    assert.match(local.value, /D1\nValue: ordinary text\nFormat: bold/);
});

test('internal paste retains numeric text and external paste still reads plain values', async t => {
    const original = view(1, [sheet('Sheet1', [cell('A1', '1E5\n')])]);
    const editor = await openWorkbook(t, original, original);
    const grid = editor.element('grid');
    const copied = clipboardEvent(grid, 'copy');
    editor.select('A2');
    clipboardEvent(grid, 'paste', copied);
    editor.select('A3');
    clipboardEvent(grid, 'paste', new Map([['text/plain', copied.get('text/plain')]]));
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A2', value: '1E5\n', literalType: 'string' },
        { sheet: 'Sheet1', address: 'A3', value: '1E5\n' },
    ]);
});

test('internal paste preserves an exact number and trailing empty text, including Undo during save', async t => {
    const raw = '0.33333333333333331';
    const numeric = (address, value) => cell(address, value, { rawType: 'number' });
    const sources = [numeric('A1', raw), cell('A2', '')];
    const before = [...sources, numeric('A3', '0.3333333333333333')];
    const original = view(1, [sheet('Sheet1', before)]);
    const saved = view(2, [sheet('Sheet1', [...sources, numeric('A3', raw), cell('A4', '')])]);
    const undone = view(3, [sheet('Sheet1', before)]);
    const firstSave = Promise.withResolvers();
    const editor = await openWorkbook(t, original, () => firstSave.promise, undone);
    const grid = editor.element('grid');
    editor.select('A1:A2');
    const copied = clipboardEvent(grid, 'copy');
    assert.equal(copied.get('text/plain'), raw + '\r\n');
    editor.select('A3');
    clipboardEvent(grid, 'paste', copied);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A3', value: raw, literalType: 'number' },
        { sheet: 'Sheet1', address: 'A4', value: '', literalType: 'string' },
    ]);

    editor.element('undo').click();
    firstSave.resolve(Response.json(saved));
    await setImmediate();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [
        { sheet: 'Sheet1', address: 'A3', value: '0.3333333333333333', literalType: 'number' },
        { sheet: 'Sheet1', address: 'A4', value: '' },
    ]);
});

test('out-of-range stored numbers reject Delete and replacement but accept format-only edits', async t => {
    const number = cell('B1', '1E-309', { rawType: 'number' });
    const original = view(1, [sheet('Sheet1', [cell('A1', 'keep'), number])]);
    const editor = await openWorkbook(t, original, original);
    const grid = editor.element('grid');
    editor.select('A1:B1');
    editor.shortcut('Delete', {});
    assert.match(editor.notice(), /B1.*numeric limits/);
    assert.equal(editor.element('cell-A1').textContent, 'keep');
    editor.select('A1');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'changed\t2']]));
    assert.match(editor.notice(), /B1.*numeric limits/);
    assert.equal(editor.element('cell-A1').textContent, 'keep');
    editor.edit('B1', '2');
    assert.match(editor.notice(), /B1.*numeric limits/);
    editor.shortcut('Escape', {});
    assert.equal(editor.value.value, number.value);
    assert.equal(editor.element('undo').disabled, true);

    editor.element('bold').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'B1', value: '', format: { bold: true }, formatOnly: true },
    ]);
});

test('pasting into validated cells distinguishes empty text from blank and respects text-only lists', async t => {
    const source = sheet('Source', [cell('A1', ''), cell('A2', '12', { rawType: 'number' })]);
    const layout = { validations: [{
        ranges: [{ startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 }], choices: ['12'], allowBlank: true,
    }] };
    const target = sheet('Inputs', [cell('A1', '12')], { layout });
    const original = view(1, [source, target]);
    const cleared = view(2, [source, sheet('Inputs', [], { layout })]);
    const editor = await openWorkbook(t, original, cleared);
    const grid = editor.element('grid');
    for (const address of ['A1', 'A2']) {
        editor.switchSheet('Source');
        editor.select(address);
        const copied = clipboardEvent(grid, 'copy');
        editor.switchSheet('Inputs');
        clipboardEvent(grid, 'paste', copied);
        assert.match(editor.notice(), /A1: Choose a value from the list/);
        assert.equal(editor.value.value, '12');
    }

    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Inputs', address: 'A1', value: '' }]);
});

test('fill down and right shift qualified ranges and preserve anchors, names, strings and function tokens', async t => {
    const original = view(1, [sheet('Sheet1', [])]);
    const editor = await openWorkbook(t, original, original);
    const formula = `=SUM('A1 O''Brien'!B$3:$C4,A1!$D5:E$6,a1:B2)+COUNTIF(Table1[A1],"A1 ""quoted""")+Limit.A1+XFE1+LOG10 (1E3)+DATE(2026,1,1)`;
    editor.edit('B2', formula);
    editor.select('B2:B3');
    editor.element('fill-down').click();
    editor.select('B2:C2');
    editor.element('fill-right').click();
    editor.save();
    await setImmediate();
    const changes = editor.requests[1].body.changes;
    assert.deepEqual(changes, [
        { sheet: 'Sheet1', address: 'B2', value: formula, formula: true },
        { sheet: 'Sheet1', address: 'B3', formula: true,
            value: `=SUM('A1 O''Brien'!B$3:$C5,A1!$D6:E$6,a2:B3)+COUNTIF(Table1[A1],"A1 ""quoted""")+Limit.A1+XFE1+LOG10 (1E3)+DATE(2026,1,1)` },
        { sheet: 'Sheet1', address: 'C2', formula: true,
            value: `=SUM('A1 O''Brien'!C$3:$C4,A1!$D5:F$6,B1:C2)+COUNTIF(Table1[A1],"A1 ""quoted""")+Limit.A1+XFE1+LOG10 (1E3)+DATE(2026,1,1)` },
    ]);
});

test('fill down and right preserve table selectors in compound lookup and logical formulas', async t => {
    const original = view(1, [sheet('Sheet1', [])]);
    const editor = await openWorkbook(t, original, original);
    const selectors = `+SUM(Sales[#Headers],Sales[[#Totals],[Amount]],Sales[[Qty]:[Amount]],Sales[@Amount],` +
        `Sales[[#This Row],[Amount]],[@Amount],[[#This Row],[A1]],Sales[ [Sales Amount]:[Net Amount] ],` +
        `Sales[[#Headers], [#Data], [A1]],Sales[[#Totals],[#Data]],Sales['[A1'] '# '@ O''Brien])`;
    const formula = `=IF(AND(A1>0,NOT(B1=$C$3)),XLOOKUP(A1,Sales[[#Data], [A1]],Sales[[#All],[Amount]],"A1 ""quoted"""),` +
        `INDEX(Sales[Sales Amount],MATCH(B1,$D1:D$4,0)))` + selectors;
    editor.edit('B2', formula);
    editor.select('B2:B3');
    editor.element('fill-down').click();
    editor.select('B2:C2');
    editor.element('fill-right').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'B2', value: formula, formula: true },
        { sheet: 'Sheet1', address: 'B3', formula: true,
            value: `=IF(AND(A2>0,NOT(B2=$C$3)),XLOOKUP(A2,Sales[[#Data], [A1]],Sales[[#All],[Amount]],"A1 ""quoted"""),` +
                `INDEX(Sales[Sales Amount],MATCH(B2,$D2:D$4,0)))` + selectors },
        { sheet: 'Sheet1', address: 'C2', formula: true,
            value: `=IF(AND(B1>0,NOT(C1=$C$3)),XLOOKUP(B1,Sales[[#Data], [A1]],Sales[[#All],[Amount]],"A1 ""quoted"""),` +
                `INDEX(Sales[Sales Amount],MATCH(C1,$D1:E$4,0)))` + selectors },
    ]);
});

test('copy and paste between sheets adjust both axes and preserve literal text beside formulas', async t => {
    const formula = `=SUM('A1 O''Brien'!C3:$D$4,A1!D$3:$D4)+COUNTIF(Table1[A1],"A1")+Limit_A1`;
    const original = view(1, [
        sheet('Sheet1', [{ ...formulaCell(formula), address: 'B2' }, cell('C3', '=SUM(A1)')]),
        sheet('Sheet2', []),
    ]);
    const editor = await openWorkbook(t, original, original);
    const grid = editor.element('grid');
    editor.select('B2:C3');
    const copied = clipboardEvent(grid, 'copy');
    assert.equal(copied.get('text/plain'), `"${formula.replaceAll('"', '""')}"\t\r\n\t=SUM(A1)`);
    // Clipboards may normalize row separators on paste.
    copied.set('text/plain', copied.get('text/plain').replaceAll('\r\n', '\n'));
    editor.switchSheet('Sheet2');
    editor.select('A1');
    clipboardEvent(grid, 'paste', copied);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet2', address: 'A1', formula: true,
            value: `=SUM('A1 O''Brien'!B2:$D$4,A1!C$3:$D3)+COUNTIF(Table1[A1],"A1")+Limit_A1` },
        { sheet: 'Sheet2', address: 'B2', value: '=SUM(A1)' },
    ]);
});

test('internal paste preserves table selectors and prefixed XLOOKUP while shifting both axes', async t => {
    const formula = `=_xlfn.XLOOKUP(C3,Sales[[#data],[A1]],Sales[Net Amount],"Sales[[#Data],[A1]]")` +
        `+OR(D$4>0,$B3=Sales[@[Sales Amount]],[[#This Row],[A1]]>0)`;
    const original = view(1, [sheet('Sheet1', [{ ...formulaCell(formula), address: 'B2' }]), sheet('Sheet2', [])]);
    const editor = await openWorkbook(t, original, original);
    const grid = editor.element('grid');
    editor.select('B2');
    const copied = clipboardEvent(grid, 'copy');
    editor.switchSheet('Sheet2');
    editor.select('A1');
    clipboardEvent(grid, 'paste', copied);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet2', address: 'A1', formula: true,
            value: `=_xlfn.XLOOKUP(B2,Sales[[#data],[A1]],Sales[Net Amount],"Sales[[#Data],[A1]]")` +
                `+OR(C$4>0,$B2=Sales[@[Sales Amount]],[[#This Row],[A1]]>0)` },
    ]);
});

test('one out-of-bounds reference leaves the entire pasted range untouched', async t => {
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'original'), cell('B1', 'keep'), cell('B2', 'copied'),
        { ...formulaCell('=A1'), address: 'C2' },
    ])]);
    const editor = await openWorkbook(t, original);
    const grid = editor.element('grid');
    editor.select('B2:C2');
    const copied = clipboardEvent(grid, 'copy');
    editor.select('A1');
    clipboardEvent(grid, 'paste', copied);
    assert.match(editor.notice(), /Cannot paste a formula into B1/);
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'keep');
    assert.equal(editor.status(), 'Saved');
});

for (const [range, layout, destination] of [
    ['A1:A2', { rowHeights: { 3: 0 } }, 'A3'],
    ['A1:B1', { columnWidths: { 3: 0 } }, 'C1'],
    ['A1:C2', { columnWidths: { 2: 0 } }, 'B3'],
    ['A1:A2', { rowHeights: { 3: 0 }, merges: [{ startRow: 3, startColumn: 1, endRow: 4, endColumn: 1 }] }, 'A3'],
]) {
    const merged = layout.merges ? ' at a merge anchor' : '';
    test(`AutoSum rejects the whole operation when ${destination} is hidden${merged}`, async t => {
        const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [cell('A1', '1'), cell('A2', '2')], { layout })]));
        editor.select(range);
        editor.element('auto-sum').click();
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), ['GET']);
        assert.match(editor.notice(), new RegExp('AutoSum needs a visible destination.*' + destination));
        assert.equal(editor.element('address').value, range);
    });
}

test('pasting into a reverse range with a hidden origin leaves every cell intact after Delete and Save', async t => {
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'hidden'), cell('A2', 'keep A2'), cell('A3', 'keep A3'),
    ], { layout: { rowHeights: { 1: 0 } } })]);
    const editor = await openWorkbook(t, original, original);
    editor.select('A3:A1');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'pasted']]));
    const notice = editor.notice();
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET']);
    assert.match(notice, /Paste needs a visible destination range/);
    assert.equal(editor.element('cell-A2').textContent, 'keep A2');
    assert.equal(editor.element('cell-A3').textContent, 'keep A3');
});

for (const [rows, hiddenRow] of [['one\ntwo', 2], ['one\ntwo\nthree', 2]]) {
    test(`paste rejects a hidden row ${hiddenRow} in a ${rows.split('\n').length}-row paste`, async t => {
        const original = view(1, [sheet('Sheet1', [cell('A1', 'keep')], { layout: { rowHeights: { [hiddenRow]: 0 } } })]);
        const editor = await openWorkbook(t, original, original);
        clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', rows]]));
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), ['GET']);
        assert.match(editor.notice(), /Paste needs a visible destination range/);
        assert.equal(editor.element('cell-A1').textContent, 'keep');
    });
}

test('a successful paste selects only the pasted range for Delete and Save', async t => {
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'old A1'), cell('A2', 'old A2'), cell('A3', 'keep A3'),
    ])]);
    const saved = view(2, [sheet('Sheet1', [cell('A3', 'keep A3')])]);
    const editor = await openWorkbook(t, original, saved);
    editor.select('A3:A1');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ntwo']]));
    assert.equal(editor.element('address').value, 'A1:A2');
    assert.equal(editor.element('grid').getAttribute('aria-activedescendant'), 'cell-A1');
    assert.equal(editor.element('cell-A2').textContent, 'two');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '' },
        { sheet: 'Sheet1', address: 'A2', value: '' },
    ]);
});

test('paste skips a read-only merge inside the range and saves both editable cells', async t => {
    const merge = { startRow: 1, startColumn: 2, endRow: 1, endColumn: 3 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const label = cell('B1', 'merged label', { readOnly: true });
    const original = view(1, [sheet('Sheet1', [label], options)]);
    const saved = view(2, [sheet('Sheet1', [cell('A1', 'one'), label, cell('D1', 'four')], options)]);
    const editor = await openWorkbook(t, original, saved);
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ttwo\tthree\tfour']]));
    assert.equal(editor.notice(), 'Skipped 2 read-only cells.');
    assert.equal(editor.element('address').value, 'A1:D1');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: 'one' },
        { sheet: 'Sheet1', address: 'D1', value: 'four' },
    ]);
    assert.equal(editor.element('cell-B1').textContent, 'merged label');
    assert.equal(editor.element('cell-B1').getAttribute('aria-colspan'), '2');
});

test('paste keeps a covered endpoint in the name box and Delete stays within the paste', async t => {
    const merge = { startRow: 1, startColumn: 2, endRow: 1, endColumn: 3 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const label = cell('B1', 'merged label', { readOnly: true });
    const outside = cell('D1', 'keep D1');
    const original = view(1, [sheet('Sheet1', [cell('A1', 'old A1'), label, outside], options)]);
    const saved = view(2, [sheet('Sheet1', [label, outside], options)]);
    const editor = await openWorkbook(t, original, saved);
    const grid = editor.element('grid');
    editor.select('D1:A1');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one\ttwo\tthree']]));
    assert.equal(editor.element('address').value, 'A1:C1');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A1');
    assert.equal(editor.element('cell-A1').textContent, 'one');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: '' }]);
});

test('a reverse paste keeps Delete on the pasted row when the endpoint anchor is above it', async t => {
    const merge = { startRow: 1, startColumn: 3, endRow: 2, endColumn: 3 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const outside = [
        cell('A1', 'keep A1'), cell('B1', 'keep B1'),
        cell('C1', 'merged label', { readOnly: true }), cell('D2', 'keep D2'),
    ];
    const original = view(1, [sheet('Sheet1', [...outside, cell('A2', 'old A2'), cell('B2', 'old B2')], options)]);
    const pasted = view(2, [sheet('Sheet1', [...outside, cell('A2', 'one'), cell('B2', 'two')], options)]);
    const cleared = view(3, [sheet('Sheet1', outside, options)]);
    const editor = await openWorkbook(t, original, pasted, cleared);
    const grid = editor.element('grid');
    editor.select('D2:A2');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one\ttwo\tthree']]));
    assert.equal(editor.notice(), 'Skipped 1 read-only cell.');
    assert.equal(editor.element('address').value, 'A2:C2');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A2');
    assert.equal(editor.element('selection').style.height, editor.element('cell-A2').style.height);
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'false');
    assert.equal(editor.element('cell-D2').getAttribute('aria-selected'), 'false');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A2', value: 'one' },
        { sheet: 'Sheet1', address: 'B2', value: 'two' },
    ]);
    assert.equal(editor.element('address').value, 'A2:C2');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [
        { sheet: 'Sheet1', address: 'A2', value: '' },
        { sheet: 'Sheet1', address: 'B2', value: '' },
    ]);
    for (const { address, value } of outside)
        assert.equal(editor.element('cell-' + address).textContent, value);
    editor.shortcut('ArrowRight', { shiftKey: true });
    assert.equal(editor.element('address').value, 'A2:D2');
});

test('a two-row paste selects and clears the whole rectangle around a read-only vertical merge', async t => {
    const merge = { startRow: 1, startColumn: 3, endRow: 2, endColumn: 3 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const outside = [cell('C1', 'merged label', { readOnly: true }), cell('D2', 'keep D2'), cell('A3', 'keep A3')];
    const editable = ['A1', 'B1', 'A2', 'B2'];
    const original = view(1, [sheet('Sheet1', [...editable.map(address => cell(address, 'old ' + address)), ...outside], options)]);
    const cleared = view(2, [sheet('Sheet1', outside, options)]);
    const editor = await openWorkbook(t, original, cleared);
    const grid = editor.element('grid');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one\ttwo\tthree\nfour\tfive\tsix']]));
    assert.equal(editor.notice(), 'Skipped 2 read-only cells.');
    assert.equal(editor.element('address').value, 'A1:C2');
    const outline = editor.element('selection');
    assert.equal(outline.hidden, false);
    assert.equal(outline.style.width, 3 * parseFloat(editor.element('cell-A1').style.width) + 'px');
    assert.equal(outline.style.height, editor.element('cell-C1').style.height);
    for (const address of [...editable, 'C1'])
        assert.equal(editor.element('cell-' + address).getAttribute('aria-selected'), 'true');
    for (const address of ['D2', 'A3'])
        assert.equal(editor.element('cell-' + address).getAttribute('aria-selected'), 'false');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, editable.map(address => ({ sheet: 'Sheet1', address, value: '' })));
    assert.equal(editor.element('address').value, 'A1:C2');
    assert.equal(editor.element('cell-C1').textContent, 'merged label');
});

test('a one-row paste keeps the highlight within the row and skips protected destinations', async t => {
    const merge = { startRow: 1, startColumn: 3, endRow: 2, endColumn: 3 };
    const protectedCells = [cell('B1', 'protected', { readOnly: true }), cell('C1', 'merged label', { readOnly: true })];
    const outside = [cell('A2', 'keep A2'), cell('B2', 'keep B2')];
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const original = view(1, [sheet('Sheet1', [cell('A1', 'old A1'), ...protectedCells, ...outside], options)]);
    const cleared = view(2, [sheet('Sheet1', [...protectedCells, ...outside], options)]);
    const editor = await openWorkbook(t, original, cleared);
    editor.select('A1:C1');
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'true');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ttwo\tthree']]));
    assert.equal(editor.notice(), 'Skipped 2 read-only cells.');
    assert.equal(editor.element('address').value, 'A1:C1');
    assert.equal(editor.element('selection').style.height, editor.element('cell-A1').style.height);
    assert.equal(editor.element('cell-B1').getAttribute('aria-selected'), 'true');
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'false');
    assert.equal(editor.element('cell-A2').getAttribute('aria-selected'), 'false');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: '' }]);
    editor.select('C1');
    assert.equal(editor.element('selection').style.height, editor.element('cell-C1').style.height);
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'true');
});

test('a reverse paste skips a covered origin and keeps the pasted bounds through Save and Delete', async t => {
    const merge = { startRow: 1, startColumn: 1, endRow: 2, endColumn: 1 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const outside = [cell('A1', 'merged label', { readOnly: true }), cell('D2', 'keep D2'), cell('B3', 'keep B3')];
    const original = view(1, [sheet('Sheet1', [...outside, cell('B2', 'old B2'), cell('C2', 'old C2')], options)]);
    const pasted = view(2, [sheet('Sheet1', [...outside, cell('B2', 'two'), cell('C2', 'three')], options)]);
    const cleared = view(3, [sheet('Sheet1', outside, options)]);
    const editor = await openWorkbook(t, original, pasted, cleared);
    const grid = editor.element('grid');
    editor.select('D2:A3');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one\ttwo\tthree']]));
    assert.equal(editor.notice(), 'Skipped 1 read-only cell.');
    assert.equal(editor.element('address').value, 'A2:C2');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-B2');
    assert.equal(editor.element('selection').style.width, 3 * parseFloat(editor.element('cell-B2').style.width) + 'px');
    assert.equal(editor.element('selection').style.height, editor.element('cell-B2').style.height);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'B2', value: 'two' },
        { sheet: 'Sheet1', address: 'C2', value: 'three' },
    ]);
    assert.equal(editor.element('address').value, 'A2:C2');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-B2');
    for (const { address } of outside)
        assert.equal(editor.element('cell-' + address).getAttribute('aria-selected'), 'false');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [
        { sheet: 'Sheet1', address: 'B2', value: '' },
        { sheet: 'Sheet1', address: 'C2', value: '' },
    ]);
    for (const { address, value } of outside)
        assert.equal(editor.element('cell-' + address).textContent, value);
    editor.shortcut('ArrowRight', {});
    assert.equal(editor.element('address').value, 'C2');
});

test('saving another edit after a covered paste keeps Delete off the editable merge anchor', async t => {
    const merge = { startRow: 1, startColumn: 1, endRow: 2, endColumn: 1 };
    const anchor = { ...merge, endRow: 1 };
    const input = { startRow: 1, startColumn: 5, endRow: 1, endColumn: 5 };
    const options = { readOnlyRanges: [{ ...merge, startRow: 2 }], layout: { merges: [merge],
        validations: [{ ranges: [anchor, input], minimum: 0, maximum: 9, allowBlank: true }] } };
    const unchanged = [cell('A1', '1'), cell('D2', 'keep D2'), cell('B3', 'keep B3')];
    const original = view(1, [sheet('Sheet1', [...unchanged, cell('E1', '2')], options)]);
    const saved = view(2, [sheet('Sheet1', [...unchanged, cell('E1', '3')], options)]);
    const editor = await openWorkbook(t, original, saved);
    const grid = editor.element('grid');
    editor.edit('E1', '3');
    editor.select('D2:A3');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one']]));
    assert.equal(editor.notice(), 'Skipped 1 read-only cell.');
    assert.equal(editor.element('address').value, 'A2');
    assert.equal(grid.getAttribute('aria-activedescendant'), null);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'E1', value: '3' }]);
    const addressAfterSave = editor.element('address').value;
    editor.shortcut('Delete', {});
    assert.deepEqual(
        { addressAfterSave, anchorAfterDelete: editor.element('cell-A1').textContent },
        { addressAfterSave: 'A2', anchorAfterDelete: '1' },
    );
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST']);
    for (const { address, value } of unchanged)
        assert.equal(editor.element('cell-' + address).textContent, value);
});

test('a one-row paste selects an editable vertical merge that Delete clears', async t => {
    const merge = { startRow: 1, startColumn: 3, endRow: 2, endColumn: 3 };
    const options = { readOnlyRanges: [{ ...merge, startRow: 2 }], layout: { merges: [merge],
        validations: [{ ranges: [merge], minimum: 0, maximum: 9, allowBlank: true }] } };
    const outside = [cell('A2', 'keep A2'), cell('B2', 'keep B2')];
    const original = view(1, [sheet('Sheet1', [cell('A1', 'old A1'), cell('B1', 'old B1'), cell('C1', '1'), ...outside], options)]);
    const cleared = view(2, [sheet('Sheet1', outside, options)]);
    const editor = await openWorkbook(t, original, cleared);
    const anchor = () => editor.element('cell-C1');
    editor.select('A1:C1');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ttwo\t3']]));
    assert.equal(editor.element('address').value, 'A1:C1');
    assert.equal(editor.element('selection').style.height, editor.element('cell-A1').style.height);
    assert.equal(anchor().textContent, '3');
    assert.equal(anchor().classList.contains('selected'), true);
    assert.equal(anchor().getAttribute('aria-selected'), 'true');
    editor.shortcut('Delete', {});
    assert.equal(anchor().textContent, '');
    assert.equal(anchor().getAttribute('aria-selected'), 'true');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '' },
        { sheet: 'Sheet1', address: 'B1', value: '' },
        { sheet: 'Sheet1', address: 'C1', value: '' },
    ]);
    assert.equal(anchor().getAttribute('aria-selected'), 'true');
    for (const { address, value } of outside)
        assert.equal(editor.element('cell-' + address).textContent, value);
});

test('paste rejects a hidden column even when a read-only merge covers it', async t => {
    const merge = { startRow: 1, startColumn: 2, endRow: 1, endColumn: 3 };
    const original = view(1, [sheet('Sheet1', [cell('A1', 'keep A1'), cell('D1', 'keep D1')], {
        readOnlyRanges: [merge], layout: { merges: [merge], columnWidths: { 3: 0 } },
    })]);
    const editor = await openWorkbook(t, original);
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ttwo\tthree\tfour']]));
    assert.match(editor.notice(), /Paste needs a visible destination range. Check C1/);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET']);
    assert.equal(editor.element('cell-A1').textContent, 'keep A1');
    assert.equal(editor.element('cell-D1').textContent, 'keep D1');
});

test('fill leaves the entire range untouched for unsupported syntax or an out-of-bounds reference', async t => {
    const invalid = [
        "=SUM('Unclosed!A1)",
        '=SUM(Sales[[#Unknown],[A1]])',
        '=SUM(Sales[[#Headers],[#Totals],[A1]])',
        '=SUM(Sales[[#Data],[#Data],[A1]])',
        '=SUM(Sales[[#Data],[A1])',
        "=SUM(Sales[A1'])",
        '=SUM(A1:B2!C3)',
        '=SUM(A:A)',
        '=A1 B2',
        '=R1C1+A1',
        '=SUM([Book.xlsx]Sheet1!A1)',
        "=SUM('[Book.xlsx]Sheet1'!A1)",
        '=SUM([Book.xlsx]Sales[Amount])',
        '=SUM([Book.xlsx]!Rate)',
        '=A1#',
        '=A10000',
    ];
    const boundarySource = 'A' + invalid.length;
    const boundaryTarget = 'A' + (invalid.length + 1);
    const original = view(1, [sheet('Sheet1', [
        formulaCell('=A3'), cell('A2', 'keep'),
        cell(boundarySource, 'source'), cell(boundaryTarget, 'original'),
        ...invalid.map((formula, index) => ({ ...formulaCell(formula), address: 'B' + (index + 1) })),
    ])]);
    const editor = await openWorkbook(t, original);
    for (let index = 0; index < invalid.length; index++) {
        const row = index + 1;
        editor.select(`A${row}:B${row + 1}`);
        editor.element('fill-down').click();
        assert.match(editor.notice(), new RegExp(`Cannot fill B${row + 1}\\.`), invalid[index]);
        assert.equal(editor.status(), 'Saved');
    }
    editor.select('A2');
    assert.equal(editor.element('cell-A2').textContent, 'keep');
    editor.select(boundaryTarget);
    assert.equal(editor.element('cell-' + boundaryTarget).textContent, 'original');
});
