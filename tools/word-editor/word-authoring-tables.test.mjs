import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode } from './test-assets.mjs';
import {
    run, paragraph, cell, table, uploadedPng, openWord, reviewLocalObjectEdits, menuItem, tableAction,
    rightClick, tablePointer, insertParagraph, wordCommands,
} from './word-authoring.fixture.mjs';

async function zoomedTable(t, columns, column, limit, nested = false) {
    const total = columns.reduce((sum, width) => sum + width, 0);
    const layout = { columns, fixedLayout: true, width: { unit: 'twips', value: total },
        canEditStructure: true, tableIndex: nested ? 1 : 0,
        rows: [{ cells: columns.map((_, i) => cell('Column ' + i, i + 1)) }] };
    const outer = { ...cell('Outer', 0), padding: { left: 150, right: 150 },
        nestedTables: [{ beforeParagraph: 1, table: layout }] };
    const word = await openWord(t, { initialTable: nested ? { columns: [12000], rows: [{ cells: [outer] }] } : layout });
    const { editor, window, document } = word;
    document.documentElement.style.setProperty('--zoom', '1.5');
    const target = editor.querySelector(`[data-table-paragraph="${column + 1}"]`).closest('td');
    const grid = target.closest('table');
    // At 150% zoom ten twips occupy one displayed pixel.
    const width = Math.min(limit, total / 10);
    const left = 60 + width * columns.slice(0, column).reduce((sum, value) => sum + value, 0) / total;
    if (nested) {
        // jsdom retains point values in computed styles. Model the browser's CSS pixels.
        grid.parentElement.style.padding = '0 10px';
        Object.defineProperty(grid.parentElement, 'clientWidth', { value: limit / 1.5 + 20 });
    } else grid.parentElement.getBoundingClientRect = () => new window.DOMRect(60, 0, limit, 40);
    grid.getBoundingClientRect = () => new window.DOMRect(60, 0, width, 40);
    target.getBoundingClientRect = () => new window.DOMRect(left, 0, width * columns[column] / total, 40);
    target.setPointerCapture = () => {};
    return { word, target, x: target.getBoundingClientRect().right - 1 };
}

test('drag saves the requested divider position as the table enters and leaves its width limit', async t => {
    for (const [columns, column, limit, delta, expected, nested] of [
        [[6000, 6000], 0, 900, 30, 6857],
        [[3000, 3000, 6000], 1, 900, 30, 3857],
        [[3000, 3000, 3000], 1, 1200, 30, 3300],
        [[3000, 3000, 3000], 1, 930, 60, 4333, true],
        [[3000, 4000, 3000], 1, 900, -60, 2700],
    ]) {
        const { word, target, x } = await zoomedTable(t, columns, column, limit, nested);
        assert.ok(tablePointer(word, target, 'pointerdown', x, 20));
        tablePointer(word, target, 'pointerup', x + delta, 20);
        await setImmediate();
        assert.deepEqual(word.requests.map(request => request.tableEdit), [
            { kind: 'columnWidth', source: 1, row: 0, column, size: expected / 20, ...(nested && { tableIndex: 1 }) },
        ]);
    }
});

test('nested AutoFit targets the measured column width within the parent cell padding', async t => {
    const { word, target, x } = await zoomedTable(t, [3000, 3000, 6000], 1, 900, true);
    const { window } = word;
    window.HTMLTableCellElement.prototype.getBoundingClientRect = function () {
        assert.ok(this.closest('.word-fit-measure'));
        return new window.DOMRect(0, 0, 200, 40);
    };
    assert.ok(tablePointer(word, target, 'dblclick', x, 20));
    await setImmediate();
    // 4500 of 13500 twips receives 200 of the available 600 unzoomed pixels.
    assert.deepEqual(word.requests[0].tableEdit,
        { kind: 'columnWidth', source: 1, tableIndex: 1, row: 0, column: 1, size: 225 });
});

test('double-click fits the widest unwrapped cell and the keyboard menu fits a wrapped row', async t => {
    const word = await openWord(t);
    const { editor, window, document, byId, requests } = word;
    // jsdom has no layout. Model two rows with different intrinsic widths.
    window.HTMLTableCellElement.prototype.getBoundingClientRect = function () {
        if (!this.closest('.word-fit-measure')) return new window.DOMRect(10, 20, 144, 60);
        if (this.style.width === 'max-content') return new window.DOMRect(0, 0, this.dataset.row === '1' ? 120 : 40, 20);
        assert.equal(this.style.width, '96px');
        return new window.DOMRect(0, 0, 96, 36);
    };
    document.documentElement.style.setProperty('--zoom', '1.5');
    const text = editor.querySelector('[data-table-paragraph="1"]');
    text.closest('td').setPointerCapture = () => {};
    for (let i = 0; i < 2; i++) {
        for (const type of ['pointerdown', 'pointerup', 'click']) tablePointer(word, text, type, 153, 40);
    }
    assert.equal(byId('word-cell-edit').hidden, true);
    assert.equal(requests.length, 0);
    assert.ok(tablePointer(word, text, 'dblclick', 153, 40));
    await setImmediate();
    assert.deepEqual(requests[0].tableEdit, { kind: 'columnWidth', source: 1, row: 0, column: 2, size: 90 });
    const bottom = editor.querySelector('[data-table-paragraph="2"]');
    bottom.focus();
    bottom.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'F10', shiftKey: true, bubbles: true, cancelable: true }));
    menuItem(word, 'AutoFit row').click();
    await setImmediate();
    assert.deepEqual(requests[1].tableEdit, { kind: 'rowHeight', source: 1, row: 1, column: 2, size: 27 });
    assertNoNode(document.querySelector('.word-fit-measure'));
    assert.equal(byId('object-dialog').open, false);
    const normal = editor.querySelector('[data-table-paragraph="1"]');
    tablePointer(word, normal, 'click', 60, 40);
    assert.equal(byId('word-cell-text').value, 'Top right');
});

test('the far side of an internal separator resizes the preceding column or header row', async t => {
    const word = await openWord(t, { initialTable: { columns: [1200, 1200], rows: [
        { header: true, cells: [cell('A', 0), cell('B', 1)] },
        { cells: [cell('C', 2), cell('D', 3)] },
    ] } });
    const { editor, window, requests } = word;
    window.HTMLTableCellElement.prototype.getBoundingClientRect = function () {
        return new window.DOMRect(Number(this.dataset.column) * 80, Number(this.dataset.row) * 40, 80, 40);
    };
    let captured;
    window.HTMLTableCellElement.prototype.setPointerCapture = function () { captured = this; };
    for (const [x, y, endX, endY] of [[81, 60, 101, 60], [120, 41, 120, 61]]) {
        const target = editor.querySelector('[data-table-paragraph="3"]');
        assert.ok(tablePointer(word, target, 'pointerdown', x, y));
        assertSameNode(captured, target.closest('td'));
        tablePointer(word, target, 'pointerup', endX, endY);
        await setImmediate();
    }
    assert.deepEqual(requests.map(request => request.tableEdit), [
        { kind: 'columnWidth', row: 1, column: 0, source: 1, size: 75 },
        { kind: 'rowHeight', row: 0, column: 1, source: 1, size: 45 },
    ]);
});

test('a failed text flush before AutoFit leaves the document draft and recovery controls available', async t => {
    const word = await openWord(t, { respond: () => Response.json({ error: 'Conflict' }, { status: 409 }) });
    const { editor, window, requests, byId } = word;
    editor.focus();
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    await setImmediate();
    window.HTMLTableCellElement.prototype.getBoundingClientRect = () => new window.DOMRect(0, 0, 100, 40);
    const target = editor.querySelector('[data-table-paragraph="1"]');
    assert.ok(tablePointer(word, target, 'dblclick', 99, 20));
    await setImmediate();
    assert.equal(requests.length, 1);
    assert.ok(requests[0].paragraphs);
    assert.equal(byId('save-status').textContent, 'Reload required');
    assert.match(byId('notice-text').textContent, /Copy your edits/);
    assert.equal(byId('object-dialog').open, false);
});

test('nested row separator targets only the inner table and blocks further writes after conflict', async t => {
    const outer = cell('Outer', 0);
    outer.nestedTables = [{ beforeParagraph: 1, table: { tableIndex: 1, canEditStructure: true,
        columns: [1200], rows: [{ cells: [cell('Inner', 1)] }] } }];
    const word = await openWord(t, { initialTable: { columns: [2400], rows: [{ cells: [outer] }] },
        respond: () => Response.json({ error: 'Changed' }, { status: 409 }) });
    const { editor, window, requests, byId } = word;
    window.HTMLTableCellElement.prototype.getBoundingClientRect = function () {
        return new window.DOMRect(0, 0, 80, this.dataset.tableIndex === '1' ? 40 : 100);
    };
    const inner = editor.querySelector('[data-table-paragraph="1"]');
    assert.ok(tablePointer(word, inner, 'dblclick', 40, 39));
    await setImmediate();
    assert.deepEqual(requests[0].tableEdit, { kind: 'rowHeight', source: 1, tableIndex: 1, row: 0, column: 0, size: 30 });
    assert.equal(byId('object-dialog').open, false);
    assert.equal(byId('save-status').textContent, 'Reload required');
    tablePointer(word, inner, 'dblclick', 40, 39);
    assert.equal(requests.length, 1);
});

test('read-only, protected and spanning cells ignore resize gestures', async t => {
    for (const options of [{ canEdit: false }, { canEditStructure: false }, {}]) {
        const word = await openWord(t, options);
        const target = word.editor.querySelector('td');
        target.getBoundingClientRect = () => new word.window.DOMRect(0, 0, 100, 50);
        for (const type of ['pointerdown', 'dblclick']) {
            assert.equal(tablePointer(word, target, type, 99, 20), false);
            assert.equal(tablePointer(word, target, type, 30, 49), false);
        }
        assert.equal(word.requests.length, 0);
    }
});

test('after Enter, table insertion flushes both paragraphs and places the table before the second', async t => {
    const word = await openWord(t, { respond(body, revision) {
        if (body.paragraphs) {
            const { paragraphs } = body;
            const blocks = paragraphs.map(({ source }) => revision.layout.blocks[source] ?? {});
            return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { ...revision.layout, blocks } };
        }
        return {
            paragraphs: [
                revision.paragraphs[0],
                paragraph(1, 'Inserted table', true),
                ...revision.paragraphs.slice(1).map(item => ({ ...item, source: item.source + 1 })),
            ],
            layout: { ...revision.layout, blocks: [{}, { table }, {}, { table }, {}] },
        };
    } });
    const { editor, window, document, requests } = word;
    editor.focus();
    const walker = document.createTreeWalker(editor, window.NodeFilter.SHOW_TEXT);
    while (walker.nextNode() && walker.currentNode.data !== 'First') {}
    const first = walker.currentNode;
    document.getSelection().setBaseAndExtent(first, 2, first, 2);
    document.dispatchEvent(new window.Event('selectionchange'));
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    await setImmediate();
    assert.equal(word.byId('save-status').dataset.state, 'dirty');
    word.click('word-insert-table');
    assert.equal(word.byId('save-status').textContent, 'Unsaved changes');
    assert.ok(word.byId('word-table-grid').matches('.editor-table-size[data-table-picker]'));
    word.input('word-table-rows', '2');
    word.input('word-table-columns', '4');
    assert.equal(word.byId('save-status').textContent, 'Draft');
    await word.submit();
    assert.equal(requests.length, 2, word.byId('object-error').textContent);
    assert.deepEqual(requests[0].paragraphs.slice(0, 2).map(p => p.runs.map(r => r.text).join('')), ['Fi', 'rst']);
    assert.deepEqual(requests[1], { version: 'v2', token: 'token-2',
        tableEdit: { kind: 'insert', source: 1, offset: 0, rows: 2, columns: 4 } });
    assert.equal(word.byId('object-dialog').open, false);
    assert.match(editor.textContent, /^FiMerged.*rst/);
    assertSameNode(document.activeElement.closest('table'), editor.querySelector('table'));
    assert.equal(editor.querySelectorAll('.word-table').length, 2);
});

test('picture insertion pins the cursor within the paragraph and rejects a moved insertion point', async t => {
    let decode;
    const word = await openWord(t, { decodeImage(image) { decode = image.onload; } });
    const { editor, window, document, byId, requests } = word;
    const cursor = offset => {
        editor.focus();
        const text = document.createTreeWalker(editor.querySelector('p'), window.NodeFilter.SHOW_TEXT).nextNode();
        document.getSelection().setBaseAndExtent(text, offset, text, offset);
        document.dispatchEvent(new window.Event('selectionchange'));
    };
    cursor(2);
    word.click('word-insert-picture');
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    for (let attempt = 0; attempt < 8 && !decode; attempt++) await setImmediate();
    cursor(3);
    decode();
    await setImmediate();
    assert.equal(byId('object-dialog').open, true);
    assert.match(byId('object-error').textContent, /insertion point changed/);
    assert.equal(requests.length, 0);
    cursor(2);
    await word.submit();
    assert.equal(requests.length, 1);
    assert.equal(requests[0].pictureInsert.source, 0);
    assert.equal(requests[0].pictureInsert.offset, 2);
});

test('table layout posts logical cells and insertion boundaries across merged cells', async t => {
    const word = await openWord(t);
    const actions = [
        [1, 2, 'rowAfter', {}, { kind: 'insertRow', row: 2, column: 2 }],
        [1, 2, 'rowBefore', {}, { kind: 'insertRow', row: 1, column: 2 }],
        [0, 0, 'columnAfter', {}, { kind: 'insertColumn', row: 0, column: 2 }],
        [1, 2, 'columnBefore', {}, { kind: 'insertColumn', row: 1, column: 2 }],
        [1, 2, 'columnAfter', {}, { kind: 'insertColumn', row: 1, column: 3 }],
        [1, 2, 'deleteRow', {}, { kind: 'deleteRow', row: 1, column: 2 }],
        [1, 2, 'deleteColumn', {}, { kind: 'deleteColumn', row: 1, column: 2 }],
        [0, 2, 'merge', {}, { kind: 'merge', row: 0, column: 2, rows: 2, columns: 1 }],
        [0, 0, 'split', {}, { kind: 'split', row: 0, column: 0 }],
        [1, 2, 'rowHeight', { size: '40.5' }, { kind: 'rowHeight', row: 1, column: 2, size: 40.5 }],
        [1, 2, 'columnWidth', { size: '85' }, { kind: 'columnWidth', row: 1, column: 2, size: 85 }],
        [1, 2, 'fill', { color: '#bada55' }, { kind: 'fill', row: 1, column: 2, color: '#BADA55' }],
        [1, 2, 'border', { color: '#123abc' }, { kind: 'border', row: 1, column: 2, color: '#123ABC' }],
        [1, 2, 'deleteTable', {}, { kind: 'deleteTable', row: 1, column: 2 }],
    ];
    for (const [index, [row, column, action, fields, expected]] of actions.entries()) {
        word.selectCell(row, column);
        word.click('word-table-layout');
        assert.equal(word.byId('word-table-context').textContent, `Row ${row + 1}, column ${column + 1}`);
        tableAction(word, action).click();
        if (['insertRow', 'insertColumn', 'deleteRow', 'deleteColumn', 'split'].includes(expected.kind)) {
            assert.equal(word.byId('object-dialog').open, false, action);
            await setImmediate();
        } else {
            assert.equal(word.byId('object-dialog').open, true, action);
            assert.equal(word.byId('save-status').dataset.state, 'saved', action);
            assert.equal(word.byId('word-table-grid').hasAttribute('data-table-picker'), false, action);
            if (action === 'deleteTable') assert.match(word.byId('word-table-action-help').textContent, /all its contents/);
            if (action === 'rowHeight') assert.equal(word.byId('word-table-size').value, '30');
            for (const [field, value] of Object.entries(fields)) word.input(`word-table-${field}`, value);
            if (Object.keys(fields).length) assert.equal(word.byId('save-status').textContent, 'Draft', action);
            await word.submit();
        }
        assert.deepEqual(word.requests[index], {
            version: `v${index + 1}`, token: `token-${index + 1}`, tableEdit: { ...expected, source: 1 },
        }, action);
    }
});

test('a direct table action refuses a changed layout after flushing paragraph edits', async t => {
    const word = await openWord(t, { respond({ paragraphs }, revision) {
        const blocks = paragraphs.map(item => revision.layout.blocks[item.source] ?? {});
        blocks.find(block => block.table).table.columns[0] += 100;
        return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { ...revision.layout, blocks } };
    } });
    await insertParagraph(word);
    rightClick(word, word.selectCell(0, 0));
    menuItem(word, 'Split merged cell').click();
    await setImmediate();
    assert.equal(word.requests.length, 1);
    assert.ok(word.requests[0].paragraphs);
    assert.equal(word.byId('object-dialog').open, true);
    assert.equal(word.byId('object-apply').disabled, true);
    assert.match(word.byId('object-error').textContent, /table changed/);
});

test('a direct deletion can be undone and a deletion without Undo requires confirmation', async t => {
    const word = await openWord(t, { respond: () => ({ history: 'proof' }) });
    const target = word.selectCell(1, 2);
    rightClick(word, target);
    menuItem(word, 'Delete column').click();
    assert.equal(word.byId('object-dialog').open, false);
    await setImmediate();
    assert.deepEqual(word.requests[0].tableEdit, { kind: 'deleteColumn', row: 1, column: 2, source: 1 });
    word.click('undo');
    await setImmediate();
    assert.equal(word.requests[1].restore, 'proof');

    const limited = await openWord(t, { content: { canReview: false } });
    limited.selectCell(1, 2);
    limited.click('word-table-layout');
    tableAction(limited, 'deleteColumn').click();
    await setImmediate();
    assert.equal(limited.requests.length, 0);
    assert.equal(limited.byId('object-dialog').open, true);
    assert.match(limited.byId('word-table-action-help').textContent, /Undo is unavailable/);
    assert.equal(limited.byId('object-apply').textContent, 'Delete');
    await limited.submit();
    assert.equal(limited.requests[0].tableEdit.kind, 'deleteColumn');
});

test('the context menu disables the last row, last column and splitting a single cell', async t => {
    const initialTable = { columns: [1200], rows: [{ cells: [cell('A', 0)] }] };
    const word = await openWord(t, { initialTable });
    rightClick(word, word.selectCell(0, 0));
    for (const action of ['Delete row', 'Delete column', 'Split merged cell']) {
        const command = menuItem(word, action);
        assert.equal(command.getAttribute('aria-disabled'), 'true');
        command.click();
    }
    await setImmediate();
    assert.equal(word.requests.length, 0);
    assert.equal(word.byId('object-dialog').open, false);
});

test('Table layout saves inline text before targeting the refreshed cell and keeps a failed draft', async t => {
    const word = await openWord(t, { respond({ objectEdit }, revision) {
        if (!objectEdit) return;
        const layout = structuredClone(revision.layout);
        layout.blocks[1].table.rows[1].cells[0] = cell(objectEdit.text, 2);
        return { layout };
    } });
    word.editor.querySelector('[data-table-paragraph="2"]').click();
    word.input('word-cell-text', 'Changed');
    word.click('word-cell-edit-layout');
    await setImmediate();
    assert.equal(word.byId('word-cell-edit').hidden, true);
    assert.equal(word.byId('object-dialog').open, true);
    assert.equal(word.byId('word-table-context').textContent, 'Row 2, column 3');
    tableAction(word, 'columnAfter').click();
    await setImmediate();
    assert.deepEqual(word.requests, [
        { version: 'v1', token: 'token-1', objectEdit: { text: 'Changed', tableParagraph: 2, source: 1 } },
        { version: 'v2', token: 'token-2', tableEdit: { kind: 'insertColumn', row: 1, column: 3, source: 1 } },
    ]);

    const locked = await openWord(t, { respond: () => new Response(null, { status: 423 }) });
    locked.editor.querySelector('[data-table-paragraph="1"]').click();
    locked.input('word-cell-text', 'Keep this draft');
    locked.click('word-table-layout');
    await setImmediate();
    assert.equal(locked.byId('object-dialog').open, false);
    assert.equal(locked.byId('word-cell-text').value, 'Keep this draft');
    assertSameNode(locked.document.activeElement, locked.byId('word-cell-text'));
    assert.match(locked.byId('word-cell-error').textContent, /locked/);
    assert.equal(locked.requests.length, 1);
});

test('Table row controls enforce leading headers and save both states from the keyboard menu', async t => {
    const initialTable = { columns: [1200], rows: [
        { cells: [cell('A', 0)] }, { cantSplit: true, cells: [cell('B', 1)] },
    ] };
    const word = await openWord(t, { initialTable, respond({ tableEdit }, revision) {
        const layout = structuredClone(revision.layout);
        layout.blocks[1].table.rows[tableEdit.row][tableEdit.kind === 'rowHeader' ? 'header' : 'cantSplit'] = tableEdit.enabled;
        return { layout };
    } });
    const { editor, window, document, byId, requests } = word;
    word.selectCell(1, 0).focus();
    const header = byId('word-table-rowHeader');
    assert.equal(header.disabled, true);
    assert.match(wordCommands(word).reason(header), /preceding/);
    const text = editor.querySelector('[data-table-paragraph="1"]');
    text.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'F10', shiftKey: true, bubbles: true, cancelable: true }));
    menuItem(word, 'Table layout').click();
    assert.equal(tableAction(word, 'rowHeader').disabled, true);
    tableAction(word, 'rowCantSplit').click();
    assertSameNode(document.activeElement, byId('word-table-row-setting'));
    assert.equal(document.activeElement.checked, true);
    assert.equal(byId('object-apply').disabled, true);
    word.click('word-table-row-setting');
    assert.equal(byId('save-status').textContent, 'Draft');
    await word.submit();
    assert.deepEqual(requests[0].tableEdit, { source: 1, row: 1, column: 0, kind: 'rowCantSplit', enabled: false });
    assertNoNode(editor.querySelector('[data-word-cant-split]'));
    for (const row of [0, 1]) {
        word.selectCell(row, 0).focus();
        const command = byId('word-table-rowHeader');
        assert.equal(command.disabled, false);
        command.click();
        word.click('word-table-row-setting');
        await word.submit();
        assert.deepEqual(requests.at(-1).tableEdit, { source: 1, row, column: 0, kind: 'rowHeader', enabled: true });
        assert.equal(editor.querySelectorAll('thead tr').length, row + 1);
        assertSameNode(document.activeElement, editor.querySelector(`th[data-row="${row}"]`));
    }
});

test('Cell margins and alignment use physical cell values and logical coordinates under a merge', async t => {
    const initialTable = structuredClone(table);
    const target = initialTable.rows[1].cells[0];
    target.padding = { top: 21, bottom: 0, left: 144, right: null };
    target.verticalAlign = 'bottom';
    initialTable.align = 'center';
    const word = await openWord(t, { initialTable, respond({ tableEdit, restore }, revision) {
        const layout = structuredClone(revision.layout);
        const grid = layout.blocks[1].table;
        const cell = grid.rows[1].cells[0];
        if (restore) grid.align = 'center';
        else if (tableEdit.kind === 'tableAlign') grid.align = tableEdit.align;
        else if (tableEdit.kind === 'cellVerticalAlign') cell.verticalAlign = tableEdit.align;
        else cell.padding = { ...cell.padding, top: 0, right: 145 };
        return { layout, history: 'proof-' + revision.version };
    } });
    const { byId, requests, editor, document } = word;
    word.selectCell(1, 2);
    word.click('word-table-layout');
    tableAction(word, 'cellMargins').click();
    assertSameNode(document.activeElement, byId('word-table-margin-top'));
    assert.equal(document.activeElement.value, '1.05');
    assert.equal(byId('word-table-margin-right').value, '');
    assert.equal(byId('word-table-margin-left').value, '7.2');
    assert.equal(byId('word-table-margin-bottom').value, '0');
    word.input('word-table-margin-left', '7.20');
    assert.equal(byId('object-apply').disabled, true);
    word.input('word-table-margin-top', '0');
    word.input('word-table-margin-right', '1584.05');
    await word.submit();
    assert.equal(requests.length, 0);
    word.input('word-table-margin-right', '7.25');
    await word.submit();
    const address = { source: 1, row: 1, column: 2 };
    assert.deepEqual(requests[0].tableEdit, { ...address, kind: 'cellMargins', margins: { top: 0, right: 7.25 } });
    assert.equal(document.activeElement.style.paddingRight, '7.25pt');
    for (const [kind, field, before, align] of [
        ['cellVerticalAlign', 'word-table-cell-align', 'bottom', 'middle'],
        ['tableAlign', 'word-table-align', 'center', 'right'],
    ]) {
        word.click('word-table-' + kind);
        assertSameNode(document.activeElement, byId(field));
        assert.equal(document.activeElement.value, before);
        assert.equal(byId('object-apply').disabled, true);
        word.input(field, align);
        await word.submit();
        assert.deepEqual(requests.at(-1).tableEdit, { ...address, kind, align });
        assert.equal(document.activeElement.style.verticalAlign, 'middle');
    }
    assert.equal(editor.querySelector('table').style.marginRight, '');
    word.click('undo');
    await setImmediate();
    assert.equal(requests.at(-1).restore, 'proof-v3');
    assert.equal(editor.querySelector('table').style.marginRight, 'auto');
});

test('A cell margin conflict retains the original and revised values for recovery', async t => {
    const initialTable = structuredClone(table);
    initialTable.rows[0].cells[0].padding = { top: 144 };
    const word = await openWord(t, { initialTable, respond: () => Response.json({}, { status: 409 }) });
    word.selectCell(0, 0);
    word.click('word-table-layout');
    tableAction(word, 'cellMargins').click();
    word.input('word-table-margin-top', '0');
    await word.submit();
    const [local, original] = reviewLocalObjectEdits(word).querySelectorAll('textarea');
    assert.match(local.value, /Cell margins.*margin top: 0/s);
    assert.match(original.value, /margin top: 7\.2/);
});

test('keyboard access reaches table layout from a cell and a conflict blocks writes', async t => {
    const word = await openWord(t, { respond: () => Response.json({}, { status: 409 }) });
    const { window, editor, byId, requests } = word;
    const text = editor.querySelector('[data-table-paragraph="2"]');
    text.focus();
    text.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'F10', shiftKey: true, bubbles: true, cancelable: true }));
    assert.equal(byId('word-object-menu').getAttribute('aria-label'), 'Table cell');
    menuItem(word, 'Edit cell text').dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'Escape', bubbles: true, cancelable: true,
    }));
    assertNoNode(byId('word-object-menu'));
    assertSameNode(word.document.activeElement, text);
    text.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'F10', shiftKey: true, bubbles: true, cancelable: true }));
    menuItem(word, 'Table layout').click();
    assert.equal(byId('object-title').textContent, 'Table layout');
    assert.ok(byId('object-dialog').classList.contains('word-layout-dialog'));
    assert.equal(byId('word-table-context').textContent, 'Row 2, column 3');
    tableAction(word, 'deleteRow').click();
    await setImmediate();
    assert.equal(byId('object-dialog').open, true);
    assert.match(byId('object-error').textContent, /Review your local edits before reopening/);
    assert.equal(byId('object-apply').disabled, true);
    const recovery = reviewLocalObjectEdits(word);
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /Delete row\nDocument block 2, row 2, column 3/);
    assert.match(original.value, /Original table layout[\s\S]*Rows: 2\nColumns: 3/);
    recovery.close();
    word.click('object-cancel');
    assertNoNode(byId('object-dialog').querySelector('[aria-controls="editor-recovery"]'));
    assert.equal(word.document.querySelector('.editor-recovery-action').hidden, true);
    assert.equal(byId('word-insert-table').disabled, true);
    assert.equal(requests.length, 1);
    assert.match(editor.textContent, /Bottom right/);
});

test('right-click actions edit the targeted cell and use merged insertion boundaries', async t => {
    const word = await openWord(t);
    const { editor, byId, document, requests } = word;
    word.selectCell(1, 2);
    const merged = editor.querySelector('[data-table-paragraph="0"]');
    assert.equal(rightClick(word, merged), true);
    menuItem(word, 'Edit cell text').click();
    assert.equal(byId('word-cell-text').value, 'Merged');
    assertSameNode(document.activeElement, byId('word-cell-text'));
    word.click('word-cell-cancel');

    assert.equal(rightClick(word, merged.closest('td')), true);
    menuItem(word, 'Insert row below').click();
    assert.equal(byId('object-dialog').open, false);
    await setImmediate();
    assert.deepEqual(requests[0].tableEdit, { kind: 'insertRow', row: 2, column: 0, source: 1 });
});

test('Word keeps native context menus for document text, links, selections and draft inputs', async t => {
    const word = await openWord(t);
    const { editor, byId, document, window } = word;
    const paragraph = editor.querySelector('[data-table-paragraph="0"]');
    const link = document.createElement('a');
    link.href = '#bookmark';
    paragraph.append(link);
    assert.equal(rightClick(word, editor.firstElementChild), false);
    assert.equal(rightClick(word, link), false);
    const selection = document.getSelection();
    selection.setBaseAndExtent(paragraph.firstChild, 0, paragraph.firstChild, 4);
    assert.equal(rightClick(word, paragraph), false);
    assert.equal(selection.toString(), 'Merg');
    selection.removeAllRanges();
    paragraph.click();
    const input = byId('word-cell-text');
    assert.equal(rightClick(word, input), false);
    assert.equal(input.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'ContextMenu', bubbles: true, cancelable: true,
    })), true);
    assertNoNode(byId('word-object-menu'));
    assert.equal(byId('word-cell-edit').hidden, false);
});

test('offline table insertion can be reviewed and a successful retry clears recovery', async t => {
    const word = await openWord(t);
    const { byId, document, window, requests } = word;
    word.click('word-insert-table');
    let online = false;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    window.dispatchEvent(new window.Event('offline'));
    await word.submit();
    assert.equal(requests.length, 0);
    assert.match(byId('object-error').textContent, /offline/);
    const recovery = reviewLocalObjectEdits(word);
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /Insert table[\s\S]*Rows: 3\nColumns: 3/);
    assert.match(original.value, /No table inserted/);
    recovery.close();

    online = true;
    window.dispatchEvent(new window.Event('online'));
    await word.submit();
    assert.equal(requests.length, 1);
    assert.equal(byId('object-dialog').open, false);
    assertNoNode(byId('object-dialog').querySelector('[aria-controls="editor-recovery"]'));
    assert.equal(document.querySelector('.editor-recovery-action').hidden, true);
});

test('nested table text and layout target the child when both tables have the same cell coordinates', async t => {
    const inner = { tableIndex: 1, canEditStructure: true, canInsertNestedTable: true,
        columns: [1200], rows: [{ cells: [cell('Inner', 1)] }] };
    const outerCell = cell('Outer before', 0);
    outerCell.paragraphs.push(...cell('Outer after', 2).paragraphs);
    outerCell.nestedTables = [{ beforeParagraph: 1, table: inner }];
    const initialTable = { columns: [2400], rows: [{ cells: [outerCell] }] };
    const word = await openWord(t, { initialTable, respond(body) {
        if (body.objectEdit) inner.rows[0].cells[0] = cell(body.objectEdit.text, 1);
    } });
    const { editor, byId, requests } = word;
    const outer = editor.querySelector('[data-word-cell][data-table-index="0"]');
    assert.deepEqual([...outer.children].map(element => element.tagName), ['P', 'TABLE', 'P']);
    outer.click();
    word.click('word-table-layout');
    assert.equal(tableAction(word, 'deleteTable').disabled, true);
    word.click('object-cancel');

    editor.querySelector('[data-table-paragraph="1"]').click();
    assert.equal(byId('word-cell-text').value, 'Inner');
    word.input('word-cell-text', 'Changed');
    word.click('word-cell-apply');
    await setImmediate();
    assert.deepEqual(requests[0], { version: 'v1', token: 'token-1',
        objectEdit: { source: 1, tableParagraph: 1, text: 'Changed' } });
    assert.equal(editor.querySelector('[data-table-paragraph="1"]').textContent, 'Changed');

    assert.equal(rightClick(word, editor.querySelector('[data-word-cell][data-table-index="1"]')), true);
    menuItem(word, 'Table layout').click();
    assert.equal(byId('word-table-context').textContent, 'Nested table, row 1, column 1');
    assert.equal(tableAction(word, 'deleteTable').disabled, false);
    tableAction(word, 'insertNested').click();
    assert.equal(byId('word-table-grid').hasAttribute('data-table-picker'), true);
    word.input('word-table-rows', '2');
    word.input('word-table-columns', '1');
    await word.submit();
    assert.deepEqual(requests[1], { version: 'v2', token: 'token-2',
        tableEdit: { source: 1, tableIndex: 1, kind: 'insertNested', row: 0, column: 0, rows: 2, columns: 1 } });

    editor.querySelector('[data-word-cell][data-table-index="1"]').click();
    word.click('word-table-layout');
    tableAction(word, 'cellPadding').click();
    assert.equal(byId('word-table-size-label').textContent, 'Cell padding (pt)');
    word.input('word-table-size', '0');
    await word.submit();
    assert.deepEqual(requests[2], { version: 'v3', token: 'token-3',
        tableEdit: { source: 1, tableIndex: 1, kind: 'cellPadding', row: 0, column: 0, size: 0 } });
    word.click('word-table-layout');
    tableAction(word, 'cellMargins').click();
    word.input('word-table-margin-bottom', '4.5');
    await word.submit();
    assert.deepEqual(requests[3].tableEdit,
        { source: 1, tableIndex: 1, kind: 'cellMargins', row: 0, column: 0, margins: { bottom: 4.5 } });
});

test('Tab saves before moving through nested cells and keeps the editor on a failed save', async t => {
    const first = cell('First nested', 1);
    first.paragraphs.push(...cell('Another paragraph in the same cell', 2).paragraphs);
    const protectedCell = cell('Protected', 3);
    protectedCell.paragraphs[0].canEditText = false;
    const inner = { tableIndex: 1, columns: [1200, 1200, 1200],
        rows: [{ cells: [first, protectedCell, cell('Last nested', 4)] }] };
    const outer = cell('Outer', 0);
    outer.nestedTables = [{ beforeParagraph: 1, table: inner }];
    const initialTable = { columns: [3600, 3600], rows: [{ cells: [outer, cell('After nesting', 5)] }] };
    let attempts = 0;
    const word = await openWord(t, { initialTable, respond(body) {
        assert.deepEqual(body.objectEdit, { source: 1, tableParagraph: 1, text: 'Updated first nested' });
        if (++attempts === 1) return Response.json({ error: 'Busy' }, { status: 423 });
        first.paragraphs[0].runs = [run(body.objectEdit.text)];
    } });
    const { editor, byId, document, window, requests } = word;
    const input = byId('word-cell-text');
    const press = (key, options = {}) => input.dispatchEvent(new window.KeyboardEvent('keydown', {
        key, bubbles: true, cancelable: true, ...options,
    }));
    editor.querySelector('[data-table-paragraph="1"]').click();
    word.input('word-cell-text', 'Updated first nested');
    press('Enter', { isComposing: true });
    assert.equal(requests.length, 0);

    press('Tab');
    await setImmediate();
    assert.equal(input.value, 'Updated first nested');
    assertSameNode(document.activeElement, input);
    assert.match(byId('word-cell-error').textContent, /locked/);
    assertSameNode(editor.querySelector('[data-table-paragraph="1"]').nextElementSibling, byId('word-cell-edit'));

    press('Tab');
    await setImmediate();
    assert.equal(requests.length, 2);
    assert.equal(input.value, 'Last nested');
    assertSameNode(document.activeElement, input);
    press('Tab', { shiftKey: true });
    assert.equal(input.value, 'Updated first nested');
    press('Tab', { shiftKey: true });
    assert.equal(input.value, 'Outer');
    editor.querySelector('[data-table-paragraph="5"]').click();
    assert.equal(input.value, 'After nesting');
    word.input('word-cell-text', 'Discard this');
    press('Escape');
    assert.equal(byId('word-cell-edit').hidden, true);
    assert.equal(editor.querySelector('[data-table-paragraph="5"]').textContent, 'After nesting');
    assert.equal(requests.length, 2);
});

test('a narrowing cell stays inline and keeps its draft and actions accessible', async t => {
    const word = await openWord(t, { viewport: { offsetLeft: 20, offsetTop: 100, width: 390, height: 600 } });
    const { editor, document, byId, window, requests } = word;
    const target = editor.querySelector('[data-table-paragraph="1"]');
    const cell = target.closest('td');
    const form = byId('word-cell-edit');
    const input = byId('word-cell-text');
    const actions = byId('word-cell-actions');
    const layout = byId('word-cell-edit-layout');
    const toolbarLayout = byId('word-table-layout');
    const viewport = window.visualViewport;
    let cellWidth = 250;
    Object.defineProperty(input, 'clientWidth', { get: () => cellWidth });
    Object.defineProperty(document.documentElement, 'clientHeight', { value: 700 });
    const pressF10 = options => document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'F10', bubbles: true, cancelable: true, ...options,
    }));

    target.click();
    assertSameNode(form.parentElement, cell);
    assert.equal(layout.disabled, false);
    word.input('word-cell-text', 'Keep this draft');
    input.setSelectionRange(2, 5);
    const people = document.querySelector('.editor-presence');
    people.hidden = false;
    people.querySelector('summary').click();
    assert.ok(people.open);
    assert.equal(form.hidden, false);
    assert.equal(byId('word-cell-error').textContent, '');
    people.querySelector('summary').click();
    cellWidth = 57;
    viewport.width = 220;
    viewport.height = 250;
    viewport.dispatchEvent(new window.Event('resize'));
    assertSameNode(form.parentElement, cell);
    assertSameNode(target.nextElementSibling, form);
    assert.equal(target.hasAttribute('data-word-inline-hidden'), true);
    assert.ok(cell.classList.contains('word-cell-editing'));
    assert.equal(actions.style.getPropertyValue('--word-cell-viewport-left'), '20px');
    assert.equal(actions.style.getPropertyValue('--word-cell-viewport-bottom'), '350px');
    assert.equal(actions.style.getPropertyValue('--word-cell-viewport-width'), '220px');
    assertSameNode(document.activeElement, input);
    assert.equal(input.value, 'Keep this draft');
    assert.deepEqual([input.selectionStart, input.selectionEnd], [2, 5]);
    assert.equal(byId('word-cell-layout').hidden, true);
    assert.equal(layout.disabled, false);
    assert.equal(toolbarLayout.disabled, false);
    assert.equal(toolbarLayout.hasAttribute('title'), false);
    pressF10({ shiftKey: true });
    assert.equal(byId('object-dialog').open, false);
    assert.equal(input.value, 'Keep this draft');

    pressF10({ altKey: true });
    assertSameNode(document.activeElement, byId('word-cell-apply'));
    pressF10({ altKey: true });
    assertSameNode(document.activeElement, input);
    assert.deepEqual([input.selectionStart, input.selectionEnd], [2, 5]);
    pressF10({ altKey: true });
    document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'Escape', bubbles: true, cancelable: true,
    }));
    assert.equal(form.hidden, true);
    assert.equal(cell.classList.contains('word-cell-editing'), false);
    assertSameNode(document.activeElement, target);
    assert.equal(requests.length, 0);

    target.click();
    assertSameNode(form.parentElement, cell);
    pressF10({ altKey: true });
    assertSameNode(document.activeElement, byId('word-cell-cancel'));
    pressF10({ altKey: true });
    pressF10({ shiftKey: true });
    assert.equal(form.hidden, false);
    assert.equal(byId('object-dialog').open, false);
    assert.equal(toolbarLayout.disabled, false);
    toolbarLayout.click();
    assert.equal(form.hidden, true);
    assert.equal(byId('object-dialog').open, true);
    assert.equal(byId('word-table-context').textContent, 'Row 1, column 3');
    word.click('object-cancel');
    assertSameNode(document.activeElement, cell);
    assert.equal(requests.length, 0);

    target.click();
    layout.click();
    assert.equal(form.hidden, true);
    assert.equal(byId('object-dialog').open, true);
});

test('cell text uses the paragraph geometry until the edited text needs more room', async t => {
    const { editor, byId, input: setInput, requests, window } = await openWord(t);
    const target = editor.querySelector('[data-table-paragraph="1"]');
    const input = byId('word-cell-text');
    const form = byId('word-cell-edit');
    target.style.cssText += 'font-family: Georgia; font-size: 15pt; line-height: 24px; text-align: right; ' +
        'margin: 2px 3px; padding-left: 4px; border-bottom: 1px solid black;';
    Object.defineProperty(target, 'currentCSSZoom', { value: 1.25 });
    target.getBoundingClientRect = () => new window.DOMRect(100, 100, 160, 31.25);
    Object.defineProperty(input, 'clientWidth', { value: 128 });
    Object.defineProperty(input, 'scrollHeight', { get: () => input.value.includes('\n') ? 48 : 24 });
    target.click();

    assertSameNode(input.form, form);
    assert.equal(form.style.marginTop, '2px');
    assert.equal(form.style.marginLeft, '3px');
    assert.equal(input.style.fontFamily, 'Georgia');
    assert.equal(input.style.fontSize, '15pt');
    assert.equal(input.style.lineHeight, '24px');
    assert.equal(input.style.textAlign, 'right');
    assert.equal(input.style.whiteSpace, 'pre-wrap');
    assert.equal(input.style.paddingLeft, '4px');
    assert.equal(input.style.height, '25px');
    const help = byId(input.getAttribute('aria-describedby'));
    assert.ok(help.classList.contains('visually-hidden'));
    assert.match(help.textContent, /Esc cancels/);

    setInput(input.id, 'Longer text\nAnother line');
    assert.equal(input.style.height, '49px');
    setInput(input.id, 'Top right');
    assert.equal(input.style.height, '25px');
    byId('word-cell-cancel').click();
    assert.equal(input.hasAttribute('style'), false);
    assert.equal(target.hasAttribute('data-word-inline-hidden'), false);
    assert.equal(requests.length, 0);
});

test('selecting a read-only nested cell clears parent layout selection', async t => {
    const outerCell = cell('Outside', 0);
    outerCell.nestedTables = [{ beforeParagraph: 1, table: { tableIndex: 1, columns: [1200],
        rows: [{ cells: [cell('Read only layout', 1)] }] } }];
    const word = await openWord(t, { initialTable: { columns: [2400], rows: [{ cells: [outerCell] }] } });
    assert.equal(word.byId('word-table-layout').hidden, false);
    assert.equal(word.byId('word-table-layout').disabled, true);
    word.selectCell(0, 0);
    assert.equal(word.byId('word-table-layout').hidden, false);
    assert.equal(word.byId('word-cell-layout').hidden, false);
    assert.equal(word.byId('word-table-layout').disabled, false);
    word.editor.querySelector('td td').click();
    assert.equal(word.byId('word-table-layout').hidden, false);
    assert.equal(word.byId('word-cell-layout').hidden, true);
    assert.equal(word.byId('word-table-layout').disabled, true);
});
