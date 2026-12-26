import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode } from './test-assets.mjs';
import {
    sheetName, scores, cells, view, openWorkbook, menuItem, workbookCommands, headerView,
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

function clipboardEvent(workbook, type, data) {
    const event = new workbook.window.Event(type, { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: {
        types: [...data.keys()],
        getData: format => data.get(format) ?? '',
        setData: (format, value) => data.set(format, value),
    } });
    workbook.grid.dispatchEvent(event);
    assert.equal(event.defaultPrevented, true);
}

function installClipboard(workbook, clipboard) {
    Object.defineProperty(workbook.window.navigator, 'clipboard', { value: clipboard });
}

test('cell menu Copy writes range TSV and preserves formulas through the native copy event', async t => {
    const initial = view();
    initial.sheets[0].cells = [
        { ...cells('1')[0], rawType: 'formula', formula: '=B3', calculated: true },
        { ...cells('Port\t"East"')[0], address: 'A2' },
    ];
    const workbook = await openWorkbook(t, initial);
    const { document, element, grid } = workbook;
    const copied = new Map();
    let copyCommands = 0;
    document.execCommand = command => {
        assert.equal(command, 'copy');
        assertSameNode(document.activeElement, grid);
        copyCommands++;
        clipboardEvent(workbook, 'copy', copied);
        return true;
    };
    workbook.select('A1:A2');
    assert.equal(workbook.context(element('cell-A2')), true);
    assert.equal(copyCommands, 0);
    menuItem(workbook, 'Copy').click();
    assert.equal(copyCommands, 1);
    assert.equal(copied.get('text/plain'), '=B3\r\n"Port\t""East"""');
    assert.ok(copied.get('application/x-cellbridge-workbook-range'));
    assert.equal(element('address').value, 'A1:A2');
    assert.equal(element('undo').disabled, true);

    workbook.select('D1');
    clipboardEvent(workbook, 'paste', copied);
    assert.equal(element('value').value, '=E3');
    assert.equal(element('cell-D2').textContent, 'Port\t"East"');
});

test('cell menu Copy can write plain text and offers a keyboard shortcut when blocked', async t => {
    const workbook = await openWorkbook(t, view());
    const { document, element, grid } = workbook;
    document.execCommand = () => false;
    const writes = [];
    installClipboard(workbook, {
        async writeText(text) {
            writes.push(text);
            if (writes.length > 1) throw new workbook.window.DOMException('Denied', 'NotAllowedError');
        },
    });
    assert.equal(workbook.key('ContextMenu'), true);
    assert.deepEqual(writes, []);
    menuItem(workbook, 'Copy').click();
    await setImmediate();
    assert.deepEqual(writes, ['Original']);
    assertSameNode(document.activeElement, grid);
    assert.equal(element('notice').hidden, true);
    workbook.key('ContextMenu');
    menuItem(workbook, 'Copy').click();
    await setImmediate();
    assert.match(element('notice-text').textContent, /Ctrl\+C or Command\+C/);
    assert.equal(element('undo').disabled, true);
    workbook.context(element('cell-D6'));
    menuItem(workbook, 'Paste copied cells').click();
    assert.equal(element('cell-D6').textContent, 'Original');
    assert.equal(element('undo').disabled, false);
});

test('cell menu Paste text reads on click, checks the whole range and records one undo', async t => {
    const workbook = await openWorkbook(t, view());
    const { element } = workbook;
    const reads = ['', '=A2\t' + 'x'.repeat(32768), '=A2\t3'];
    let read = 0;
    installClipboard(workbook, {
        async readText() {
            if (read++ === 0) throw new workbook.window.DOMException('Denied', 'NotAllowedError');
            return reads[read - 2];
        },
    });
    const paste = async () => {
        menuItem(workbook, 'Paste text').click();
        await setImmediate();
    };
    workbook.key('ContextMenu');
    assert.equal(read, 0);
    await paste();
    assert.match(element('notice-text').textContent, /Ctrl\+V or Command\+V/);
    workbook.key('ContextMenu');
    await paste();
    assert.match(element('notice-text').textContent, /no text to paste/);
    workbook.key('ContextMenu');
    await paste();
    assert.match(element('notice-text').textContent, /32,767 characters/);
    assert.equal(element('cell-A1').textContent, 'Original');
    assert.equal(element('undo').disabled, true);

    workbook.key('ContextMenu');
    await paste();
    assert.equal(element('cell-A1').textContent, '=A2');
    assert.equal(element('cell-B1').textContent, '3');
    assert.equal(element('address').value, 'A1:B1');
    element('undo').click();
    assert.equal(element('cell-A1').textContent, 'Original');
    assert.equal(element('cell-B1').textContent, '');
    assert.equal(element('undo').disabled, true);
    assert.equal(workbook.requests.length, 1);
});

test('cell menu Paste text abandons a delayed read after selection, sheet or edit changes', async t => {
    const workbook = await openWorkbook(t, view());
    const { document, element, grid } = workbook;
    let delayed;
    installClipboard(workbook, { readText: () => (delayed = Promise.withResolvers()).promise });
    const switchSheet = index => document.querySelector(`#sheets button:nth-child(${index})`).click();
    for (const changeTarget of [
        () => { workbook.select('B1'); workbook.select('A1'); },
        () => { switchSheet(2); switchSheet(1); },
        () => {
            workbook.key('F2');
            workbook.key('Escape', {}, element('cell-editor'));
        },
    ]) {
        assert.equal(workbook.key('ContextMenu'), true);
        menuItem(workbook, 'Paste text').click();
        changeTarget();
        delayed.resolve('Stale');
        await setImmediate();
        assert.equal(element('cell-A1').textContent, 'Original');
        assert.equal(element('undo').disabled, true);
    }
    assert.equal(element('address').value, 'A1');
    assertSameNode(document.activeElement, grid);
    assert.equal(workbook.requests.length, 1);
});

test('cell menu Paste text abandons a delayed read after the revision and edit permissions change', async t => {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const scope = { presenceScope: 'clipboard-workbook' };
    const refreshed = { ...view(2, 'Peer'), ...scope, canEdit: false, canWrite: false };
    const workbook = await openWorkbook(t, { ...view(), ...scope }, refreshed);
    const delayed = Promise.withResolvers();
    installClipboard(workbook, { readText: () => delayed.promise });
    assert.equal(workbook.key('ContextMenu'), true);
    menuItem(workbook, 'Paste text').click();
    workbook.reportPeerVersion('v2');
    t.mock.timers.tick(5000);
    await setImmediate();
    assert.equal(workbook.element('save-status').textContent, 'View only');
    delayed.resolve('Stale');
    await setImmediate();
    assert.equal(workbook.element('cell-A1').textContent, 'Peer');
    assert.equal(workbook.element('undo').disabled, true);
    assert.equal(workbook.key('ContextMenu'), false);
    assert.deepEqual(workbook.requests.map(({ method }) => method), ['GET', 'GET']);
});

test('cell menu on a validated worksheet combines editing with visible input navigation', async t => {
    const initial = view();
    initial.sheets[0].layout = {
        columnWidths: { 3: 0 },
        validations: [{ ranges: [{ startRow: 1, startColumn: 2, endRow: 1, endColumn: 4 }],
            minimum: 1, maximum: 3, allowBlank: false }],
    };
    const workbook = await openWorkbook(t, initial);
    const { document, element, grid } = workbook;
    const writes = [];
    installClipboard(workbook, { async writeText(text) { writes.push(text); } });
    const commands = workbookCommands(workbook);
    assert.equal(commands.find('AutoFit column width').disabled, false);
    assert.ok(commands.suggested.includes('autoFit-column'));
    assert.equal(commands.find('Next input').disabled, false);
    assert.ok(!commands.suggested.includes('next-input'));
    assert.equal(workbook.context(element('cell-A1')), true);
    assert.deepEqual([...document.querySelectorAll('[role="menuitem"]')].map(item => item.getAttribute('aria-label')),
        ['Copy', 'Paste copied cells', 'Paste values', 'Paste formatting', 'Transpose', 'Paste text', 'Clear contents',
            'Add link', 'Next input', 'Previous input', 'Apply borders', 'Create table']);
    menuItem(workbook, 'Add link').click();
    assert.equal(element('hyperlink-kind').value, 'web');
    assert.equal(element('hyperlink-kind').disabled, false);
    workbook.input('linkType', 'internal');
    assert.equal(element('hyperlink-url').disabled, true);
    workbook.input('targetAddress', 'B1');
    assert.equal(element('structure-apply').disabled, false);
    element('structure-cancel').click();
    assert.equal(workbook.key('ContextMenu'), true);
    menuItem(workbook, 'Copy').click();
    await setImmediate();
    assert.deepEqual(writes, ['Original']);
    assert.equal(workbook.key('ContextMenu'), true);
    menuItem(workbook, 'Previous input').click();
    assert.equal(element('address').value, 'D1');
    assert.equal(workbook.key('F10', { shiftKey: true }), true);
    menuItem(workbook, 'Next input').click();
    assert.equal(element('address').value, 'B1');
    assertSameNode(document.activeElement, grid);
    assert.ok(workbookCommands(workbook).suggested.includes('next-input'));
    assert.match(workbookCommands(workbook).reason(element('bold')), /values only/);
    assert.match(workbookCommands(workbook).find('Clear contents').reason, /requires a value/);
    for (const axis of ['row', 'column']) {
        assert.equal(workbook.context(document.querySelector('.' + axis + '-header button')), true);
        menuItem(workbook, axis === 'row' ? 'Set row height' : 'Set column width');
        menuItem(workbook, 'Insert ' + axis);
        menuItem(workbook, 'Delete ' + axis);
        workbook.key('Escape', {}, document.activeElement);
    }
    assert.equal(workbook.requests.length, 1);
});

test('hiding selected columns and unhiding a neighboring band keeps unrelated hidden columns intact', async t => {
    const initial = view(), hidden = { ...view(2), history: 'h2' };
    initial.sheets[0].layout.columnWidths = { 1: 0 };
    hidden.sheets[0].layout.columnWidths = { 1: 0, 3: 0, 4: 0 };
    const workbook = await openWorkbook(t, initial, hidden, { ...initial, version: 'v3', history: 'h3' });
    workbook.select('C1:D1');
    workbook.clickCommand('hideColumns');
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'columnWidth', sheet: sheetName, range: 'C1:D1', type: 'hide' });
    assert.equal(workbook.element('address').value, 'E1');
    workbook.document.querySelector('.column-header[aria-colindex="3"] button').click();
    assert.ok(menuItem(workbook, 'Unhide column A'));
    menuItem(workbook, 'Unhide columns C–D').click();
    await setImmediate();
    assert.deepEqual(workbook.requests[2].body.edit, { kind: 'columnWidth', sheet: sheetName, range: 'C1:D1', type: 'unhide' });
    assert.equal(workbook.document.querySelector('.column-header[aria-colindex="2"]').hidden, true);
    assert.equal(workbook.dialog.open, false);
});

test('a column heading deletes the targeted column directly and supports Undo', async t => {
    const workbook = await openWorkbook(t, view(), { ...view(2), history: 'h2' }, view(3));
    const button = workbook.document.querySelector('.column-header[aria-colindex="4"] button');
    button.click();
    assert.equal(button.getAttribute('aria-expanded'), 'true');
    assert.equal(workbook.document.querySelector('[role="menu"]').getAttribute('aria-label'), 'Column C actions');
    menuItem(workbook, 'Delete column').click();
    assert.equal(button.getAttribute('aria-expanded'), 'false');
    assert.equal(workbook.dialog.open, false);
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'deleteColumn', sheet: sheetName, range: 'C1' });
    workbook.element('undo').click();
    await setImmediate();
    assert.equal(workbook.requests[2].body.restore, 'h2');
});

test('right-click in a range preserves it and Clear contents skips protected cells', async t => {
    const initial = view();
    initial.sheets[0].cells.push({ ...cells('Second')[0], address: 'A2' },
        { ...cells('Protected')[0], address: 'A3', readOnly: true });
    const workbook = await openWorkbook(t, initial);
    const { document, element, grid } = workbook;
    workbook.select('A1:A3');
    assert.equal(workbook.context(element('cell-A2')), true);
    const menu = document.querySelector('[role="menu"]');
    assert.equal(menu.getAttribute('aria-label'), 'Worksheet actions for A1:A3');
    assert.equal(menu.style.left, '120px');
    assert.equal(menu.style.top, '80px');
    assert.equal(element('address').value, 'A1:A3');
    assert.equal(element('structure-dialog').open, false);
    menuItem(workbook, 'Clear contents').click();
    assert.equal(element('cell-A1').textContent, '');
    assert.equal(element('cell-A2').textContent, '');
    assert.equal(element('cell-A3').textContent, 'Protected');
    assertSameNode(document.activeElement, grid);
    element('undo').click();
    assert.equal(element('cell-A1').textContent, 'Original');
    assert.equal(element('cell-A2').textContent, 'Second');
    assert.equal(workbook.requests.length, 1);
});

test('right-click outside a selection targets the clicked cell and offers its applicable commands', async t => {
    const initial = headerView();
    initial.sheets[0].layout.merges = [{ startRow: 6, startColumn: 4, endRow: 7, endColumn: 5 }];
    const workbook = await openWorkbook(t, initial, view(2));
    const { document, element } = workbook;
    workbook.select('A1:A2');
    assert.equal(workbook.context(element('cell-B2')), true);
    assert.equal(element('address').value, 'B2');
    assert.equal(menuItem(workbook, 'Clear contents').getAttribute('aria-disabled'), 'true');
    menuItem(workbook, 'Rename table header').click();
    assert.equal(workbook.dialog.open, false);
    assertSameNode(document.activeElement, element('cell-editor'));
    assert.equal(element('cell-editor').value, 'Price');
    workbook.key('Escape', {}, element('cell-editor'));
    assert.equal(workbook.context(element('cell-D6')), true);
    assert.equal(element('address').value, 'D6');
    assertNoNode(document.querySelector('[role="menuitem"][aria-label="Merge cells"]'));
    menuItem(workbook, 'Unmerge cells').click();
    assert.equal(workbook.dialog.open, false);
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'split', sheet: sheetName, range: 'D6' });
    assert.equal(workbook.dialog.open, false);
});

test('keyboard menus target the active cell and its row without changing the selection', async t => {
    const workbook = await openWorkbook(t, view(), view(2));
    const { document, element, grid } = workbook;
    workbook.select('B4:B3');
    element('cell-B4').getBoundingClientRect = () => ({ left: 142, top: 50, bottom: 70 });
    assert.equal(workbook.key('F10', { shiftKey: true }), true);
    const menu = document.querySelector('[role="menu"]');
    assert.equal(menu.getAttribute('aria-label'), 'Worksheet actions for B3:B4');
    assert.equal(menu.style.left, '142px');
    assert.equal(menu.style.top, '74px');
    assert.deepEqual([...menu.querySelectorAll('[role="menuitem"]')].map(item => item.getAttribute('aria-label')),
        ['Copy', 'Paste copied cells', 'Paste values', 'Paste formatting', 'Transpose', 'Paste text', 'Clear contents',
            'Apply borders', 'Resize table']);
    workbook.key('Escape', {}, document.activeElement);
    assertNoNode(document.querySelector('[role="menu"]'));
    assertSameNode(document.activeElement, grid);
    const row = document.querySelector('.row-header[data-row="3"] button');
    row.focus();
    assert.equal(workbook.key('ContextMenu', {}, row), true);
    assert.equal(element('address').value, 'B3:B4');
    menuItem(workbook, 'Set row height').click();
    assertSameNode(document.activeElement, element('structure-size'));
    workbook.input('size', '24');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'rowHeight', sheet: sheetName, range: 'B4', size: 24 });
});

test('row and column header context menus keep the cell selection and target the header', async t => {
    const workbook = await openWorkbook(t, view(), { ...view(2), history: 'h2' }, { ...view(3), history: 'h3' });
    const { document, element } = workbook;
    workbook.select('B4');
    const row = document.querySelector('.row-header[data-row="1"] button');
    assert.equal(workbook.context(row), true);
    assert.equal(document.querySelector('[role="menu"]').getAttribute('aria-label'), 'Row 2 actions');
    assert.equal(element('address').value, 'B4');
    menuItem(workbook, 'Set row height').click();
    assert.equal(element('structure-heading').textContent, 'Set row height');
    assert.match(element('structure-selection').textContent, /B2$/);
    element('structure-cancel').click();

    assert.equal(workbook.context(row), true);
    menuItem(workbook, 'Insert row').click();
    assert.equal(workbook.dialog.open, false);
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'insertRow', sheet: sheetName, range: 'B2' });
    assert.equal(element('address').value, 'B4');

    const column = document.querySelector('.column-header[aria-colindex="3"] button');
    assert.equal(workbook.context(column), true);
    menuItem(workbook, 'Set column width').click();
    assert.equal(workbook.dialog.open, true);
    assertSameNode(document.activeElement, element('structure-size'));
    assert.match(element('structure-selection').textContent, /B4$/);
    element('structure-cancel').click();
    assert.equal(workbook.requests.length, 2);

    assert.equal(column.tabIndex, 0);
    column.focus();
    assert.equal(workbook.key('F10', { shiftKey: true }, column), true);
    assert.equal(document.querySelector('[role="menu"]').getAttribute('aria-label'), 'Column B actions');
    assert.equal(element('structure-dialog').open, false);
    assert.equal(workbook.requests.length, 2);
    menuItem(workbook, 'Insert column').click();
    assert.equal(workbook.dialog.open, false);
    await setImmediate();
    assert.deepEqual(workbook.requests[2].body, {
        version: 'v2', history: 'h2', edit: { kind: 'insertColumn', sheet: sheetName, range: 'B4' },
    });
});

test('the cell context menu merges the selected range on click', async t => {
    const merged = view(2);
    merged.sheets[0].layout.merges = [{ startRow: 2, startColumn: 5, endRow: 4, endColumn: 6 }];
    const workbook = await openWorkbook(t, view(), merged);
    workbook.select('E2:F4');
    assert.equal(workbook.context(workbook.element('cell-E2')), true);
    menuItem(workbook, 'Merge cells').click();
    assert.equal(workbook.dialog.open, false);
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'merge', sheet: sheetName, range: 'E2:F4' });
    assert.equal(workbook.dialog.open, false);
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
