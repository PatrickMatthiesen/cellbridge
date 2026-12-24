import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-menu.js', 'workbook-client.js', 'workbook-summary.js', 'workbook-charts.js',
    'editor-session.js', 'workbook.js',
].map(name => readFile(new URL(name, assets), 'utf8')));
const workbookId = '19e24826-d120-4747-9e4b-c67676760c17';

const view = (layout, version = 'v1') => ({
    name: 'Budget', canWrite: true, canEdit: true, version, csrfToken: 'token-' + version,
    sheets: [{ name: 'Plan', readOnly: false, readOnlyRanges: [], cells: [
        { address: 'A1', rawType: 'string', value: 'Original', formula: null, readOnly: false },
    ], layout }],
});

async function openWorkbook(t, initial, reply) {
    const url = '/api/workbooks/' + workbookId;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', workbookId).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + workbookId, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
    const { document, Event, KeyboardEvent, PointerEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    assert.equal(grid.hidden, true);
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    // WebKit can return no inherited dimensions for the hidden grid.
    const getComputedStyle = window.getComputedStyle.bind(window);
    window.getComputedStyle = (target, pseudoElement) => target === grid && grid.hidden
        ? grid.style
        : getComputedStyle(target, pseudoElement);
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    let captured;
    grid.setPointerCapture = id => { captured = id; };
    grid.hasPointerCapture = id => captured === id;
    grid.releasePointerCapture = () => { captured = undefined; };
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} };
    for (const dialog of document.querySelectorAll('dialog')) {
        dialog.showModal = () => dialog.setAttribute('open', '');
        dialog.close = () => {
            dialog.removeAttribute('open');
            dialog.dispatchEvent(new Event('close'));
        };
    }
    const writes = [];
    window.fetch = async (_, { method, body }) => {
        if (method === 'GET') return Response.json(initial);
        writes.push(JSON.parse(body));
        assert.ok(reply, 'Unexpected workbook write');
        return Response.json(await (typeof reply === 'function' ? reply(writes.at(-1), writes.length) : reply));
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(grid.hidden, false, element('notice-text').textContent);

    const pointer = (target, type, x, y, options = {}) => target.dispatchEvent(new PointerEvent(type, {
        pointerId: 1, isPrimary: true, buttons: ['pointerdown', 'pointermove'].includes(type) ? 1 : 0,
        clientX: x, clientY: y, bubbles: true, cancelable: true, ...options,
    }));
    return {
        window, element, grid, pointer, writes,
        dialog: element('structure-dialog'),
        preview: grid.querySelector('.axis-resize-preview'),
        column: index => document.querySelector(`.column-header[aria-colindex="${index + 2}"]`),
        row: index => document.querySelector(`.row-header[data-row="${index}"]`),
        select(range) {
            const box = element('address');
            box.value = range;
            box.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', cancelable: true }));
        },
    };
}

test('the initially hidden grid renders saved cells with geometry from the document root', async t => {
    const { element, grid } = await openWorkbook(t, view());
    const cell = element('cell-A1');
    assert.equal(cell?.textContent, 'Original');
    const selection = element('selection').style;
    assert.deepEqual([selection.left, selection.top, selection.width, selection.height], [
        '46px', '28px', '126px', '28px',
    ]);

    element('zoom-in').click();
    assert.equal(grid.style.getPropertyValue('--row-height'), '31px');
    assert.equal(grid.style.getPropertyValue('--cell-font'), '15.4px');
    assert.equal(element('cell-A1').textContent, 'Original');
    assert.deepEqual([selection.left, selection.top, selection.width, selection.height], [
        '46px', '31px', '139px', '31px',
    ]);
});

test('column drag converts the zoomed default width and saves on release', async t => {
    const layout = { defaultColumnWidth: 10, columnWidths: { 1: 0 } };
    const workbook = await openWorkbook(t, view(layout), view({
        ...layout, columnWidths: { 1: 0, 2: 11.43 },
    }, 'v2'));
    const { element, grid, pointer, column, dialog, preview, writes } = workbook;
    element('zoom-in').click();
    element('zoom-in').click();
    workbook.select('D5');
    assert.equal(column(0).hidden, true);
    assert.equal(column(1).style.flexBasis, '84px');
    pointer(column(1).querySelector('.axis-divider'), 'pointerdown', 125, 10);
    assert.equal(grid.hasPointerCapture(1), true);
    pointer(grid, 'pointermove', 137, 10);
    assert.equal(preview.hidden, false);
    assert.equal(preview.textContent, 'Column B · 11.43 characters');
    assert.equal(preview.style.getPropertyValue('--resize-divider'), '142px');
    assert.equal(column(1).style.flexBasis, '84px');
    assert.equal(dialog.open, false);
    assert.equal(writes.length, 0);

    pointer(grid, 'pointerup', 137, 10);
    assert.equal(grid.hasPointerCapture(1), false);
    assert.equal(preview.hidden, true);
    assert.equal(dialog.open, false);
    await setImmediate();
    assert.deepEqual(writes, [{ version: 'v1', edit: { kind: 'columnWidth', sheet: 'Plan', range: 'B5', size: 11.43 } }]);
    assert.equal(column(1).style.flexBasis, '96px');
    assert.equal(dialog.open, false);
});

test('row drag keeps the header across horizontal scroll and survives vertical virtualization', async t => {
    const workbook = await openWorkbook(t, view({ rowHeights: { 1: 0, 2: 30 } }),
        view({ rowHeights: { 1: 0, 2: 39 } }, 'v2'));
    const { window, grid, pointer, row, dialog, preview, writes } = workbook;
    workbook.select('D5');
    assert.equal(row(0), null);
    const header = row(1);
    pointer(header.querySelector('.axis-divider'), 'pointerdown', 14, 65);
    grid.scrollLeft = 900;
    grid.dispatchEvent(new window.Event('scroll'));
    await new Promise(resolve => window.requestAnimationFrame(resolve));
    assert.equal(row(1), header);
    grid.scrollTop = 900;
    grid.dispatchEvent(new window.Event('scroll'));
    await new Promise(resolve => window.requestAnimationFrame(resolve));
    assert.equal(header.isConnected, false);
    grid.scrollTop = 0;
    grid.dispatchEvent(new window.Event('scroll'));
    await new Promise(resolve => window.requestAnimationFrame(resolve));
    pointer(grid, 'pointermove', 14, 77);
    assert.equal(preview.textContent, 'Row 2 · 39 pt');
    assert.equal(preview.style.getPropertyValue('--resize-divider'), '80px');
    assert.equal(row(1).parentElement.style.height, '40px');
    assert.equal(writes.length, 0);
    pointer(grid, 'pointerup', 14, 77);
    assert.equal(dialog.open, false);
    await setImmediate();
    assert.deepEqual(writes, [{ version: 'v1', edit: { kind: 'rowHeight', sheet: 'Plan', range: 'D2', size: 39 } }]);
    assert.equal(row(1).parentElement.style.height, '52px');
    assert.equal(dialog.open, false);
});

test('resizing a frozen row or column ignores scrolling during the drag', async t => {
    const { grid, pointer, column, row, preview } = await openWorkbook(t, view({ frozenRows: 1, frozenColumns: 1 }));
    pointer(row(0).querySelector('.axis-divider'), 'pointerdown', 10, 48);
    grid.scrollTop = 700;
    pointer(grid, 'pointermove', 10, 60);
    assert.equal(preview.style.getPropertyValue('--resize-divider'), '60px');
    assert.equal(preview.textContent, 'Row 1 · 24 pt');
    pointer(grid, 'pointercancel', 10, 60);
    pointer(column(0).querySelector('.axis-divider'), 'pointerdown', 110, 10);
    grid.scrollLeft = 500;
    pointer(grid, 'pointermove', 116, 10);
    assert.equal(preview.style.getPropertyValue('--resize-divider'), '116px');
    assert.equal(preview.textContent, 'Column A · 10 characters');
});

for (const [axis, delta, size] of [['row', -1000, 0], ['row', 4000, 409], ['column', 4000, 255]]) {
    test(`${axis} drag clamps its saved size to ${size}`, async t => {
        const isRow = axis === 'row';
        const layout = { [isRow ? 'rowHeights' : 'columnWidths']: { 1: size } };
        const { grid, pointer, row, column, dialog, writes } = await openWorkbook(t, view(), view(layout, 'v2'));
        const header = axis === 'row' ? row(0) : column(0);
        pointer(header.querySelector('.axis-divider'), 'pointerdown', 10, 10);
        pointer(grid, 'pointerup', axis === 'row' ? 10 : 10 + delta, axis === 'row' ? 10 + delta : 10);
        assert.equal(dialog.open, false);
        await setImmediate();
        assert.deepEqual(writes, [{ version: 'v1', edit: {
            kind: isRow ? 'rowHeight' : 'columnWidth', sheet: 'Plan', range: 'A1', size,
        } }]);
        assert.equal(dialog.open, false);
    });
}

for (const cancel of ['Escape', 'blur', 'focusout', 'pointercancel', 'lostpointercapture', 'released button', 'returned to start']) {
    test(`cancels the preview on ${cancel} without applying or opening actions`, async t => {
        const { window, element, grid, pointer, column, dialog, preview, writes } = await openWorkbook(t, view());
        const header = column(0);
        pointer(header.querySelector('.axis-divider'), 'pointerdown', 171, 10);
        pointer(grid, 'pointermove', 195, 10);
        assert.equal(preview.hidden, false);
        if (cancel === 'Escape') {
            grid.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
        } else if (cancel === 'blur') {
            window.dispatchEvent(new window.Event('blur'));
        } else if (cancel === 'focusout') {
            grid.dispatchEvent(new window.Event('focusout', { bubbles: true }));
        } else if (cancel === 'released button') {
            pointer(grid, 'pointermove', 195, 10, { buttons: 0 });
        } else if (cancel !== 'returned to start') {
            pointer(grid, cancel, 195, 10);
        }
        pointer(grid, 'pointerup', cancel === 'returned to start' ? 171 : 195, 10);
        assert.equal(preview.hidden, true);
        assert.equal(grid.hasPointerCapture(1), false);
        assert.equal(dialog.open, false);
        assert.equal(window.CellBridgeMenu.isOpen, false);
        assert.equal(header.style.flexBasis, '126px');
        assert.equal(element('cell-A1').textContent, 'Original');
        assert.equal(writes.length, 0);
    });
}

test('a divider tap and other pointers leave the size and header button alone', async t => {
    const { window, grid, pointer, column, dialog, preview, writes } = await openWorkbook(t, view());
    const divider = column(0).querySelector('.axis-divider');
    pointer(divider, 'pointerdown', 171, 10, { button: 2, buttons: 2 });
    assert.equal(grid.hasPointerCapture(1), false);
    pointer(divider, 'pointerdown', 171, 10, { isPrimary: false });
    assert.equal(grid.hasPointerCapture(1), false);
    pointer(divider, 'pointerdown', 171, 10);
    pointer(grid, 'pointermove', 200, 10, { pointerId: 2 });
    pointer(grid, 'pointerup', 200, 10, { pointerId: 2 });
    assert.equal(grid.hasPointerCapture(1), true);
    assert.equal(preview.hidden, true);
    pointer(grid, 'pointerup', 172, 20);
    divider.click();
    assert.equal(dialog.open, false);
    assert.equal(window.CellBridgeMenu.isOpen, false);
    column(0).querySelector('button').click();
    assert.equal(window.CellBridgeMenu.isOpen, true);
    assert.equal(writes.length, 0);
});

test('a drag during a draft saves the width with the cell and accepts a second drag while saving', async t => {
    const readOnly = view();
    readOnly.sheets[0].readOnly = true;
    const protectedWorkbook = await openWorkbook(t, readOnly);
    protectedWorkbook.pointer(protectedWorkbook.column(0).querySelector('.axis-divider'), 'pointerdown', 171, 10);
    assert.equal(protectedWorkbook.grid.hasPointerCapture(1), false);

    const save = Promise.withResolvers();
    const layout = { defaultColumnWidth: 10, columnWidths: { 2: 0 } };
    const saved = (version, width) => {
        const workbook = view({ ...layout, columnWidths: { 1: width, 2: 0 } }, version);
        workbook.sheets[0].cells[0].value = 'Draft';
        return workbook;
    };
    const { window, element, grid, pointer, column, dialog, writes } = await openWorkbook(t, view(layout),
        (_, number) => number === 1 ? save.promise : saved('v3', 13));
    pointer(column(1).querySelector('.axis-divider'), 'pointerdown', 171, 10);
    assert.equal(grid.hasPointerCapture(1), false);
    const value = element('value');
    value.focus();
    value.value = 'Draft';
    value.dispatchEvent(new window.Event('input'));
    value.setSelectionRange(2, 4);
    pointer(column(0).querySelector('.axis-divider'), 'pointerdown', 171, 10);
    assert.equal(grid.hasPointerCapture(1), true);
    pointer(grid, 'pointerup', 178, 10);
    assert.equal(column(0).style.flexBasis, '77px');
    assert.equal(element('cell-A1').style.width, '77px');
    assert.equal(value.value, 'Draft');
    assert.equal(window.document.activeElement, value);
    assert.deepEqual([value.selectionStart, value.selectionEnd], [2, 4]);
    assert.equal(writes.length, 0);
    element('save').click();
    await setImmediate();
    assert.equal(writes.length, 1);
    assert.deepEqual(writes[0], { version: 'v1', changes: [{ sheet: 'Plan', address: 'A1', value: 'Draft' }],
        dimensions: [{ sheet: 'Plan', axis: 'column', index: 1, size: 11 }] });
    assert.equal(element('save-status').textContent, 'Saving…');
    pointer(column(0).querySelector('.axis-divider'), 'pointerdown', 171, 10);
    assert.equal(grid.hasPointerCapture(1), true);
    pointer(grid, 'pointerup', 185, 10);
    assert.equal(column(0).style.flexBasis, '91px');
    assert.equal(element('cell-A1').style.width, '91px');
    assert.equal(dialog.open, false);
    save.resolve(saved('v2', 11));
    await setImmediate();
    assert.equal(column(0).style.flexBasis, '91px');
    assert.deepEqual(writes[1], { version: 'v2', changes: [],
        dimensions: [{ sheet: 'Plan', axis: 'column', index: 1, size: 13 }] });
    assert.equal(element('save-status').textContent, 'Saved');
});

test('Undo restores an inherited width while keeping the unfinished formula and local cell edits', async t => {
    const { window, element, grid, pointer, column, writes } = await openWorkbook(t, view({ defaultColumnWidth: 10 }));
    const value = element('value');
    value.focus();
    value.value = '=MONTH(B2';
    value.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType: 'insertText' }));
    value.blur();
    pointer(column(0).querySelector('.axis-divider'), 'pointerdown', 120, 10);
    pointer(grid, 'pointerup', 141, 10);
    assert.equal(column(0).style.flexBasis, '91px');
    element('undo').click();
    assert.equal(column(0).style.flexBasis, '70px');
    assert.equal(element('cell-A1').style.width, '70px');
    assert.equal(element('cell-B1').style.left, '116px');
    assert.equal(value.value, '=MONTH(B2');
    element('redo').click();
    assert.equal(column(0).style.flexBasis, '91px');
    assert.equal(element('cell-A1').style.width, '91px');
    assert.equal(element('cell-B1').style.left, '137px');
    assert.equal(writes.length, 0);
});
