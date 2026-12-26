import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, readAsset } from './test-assets.mjs';
import {
    id, sheetName, cells, view, openWorkbook, warnsBeforeUnload, reviewStructure, menuItem, workbookCommands,
    headerView,
} from './workbook-structure.fixture.mjs';

test('toolbar panels focus the first applicable action and return to their trigger on Escape', async t => {
    const initial = view();
    Object.assign(initial.sheets[0].layout, { canEditDropdowns: true, canEditValidations: true });
    const workbook = await openWorkbook(t, initial);
    const { document, element, key } = workbook;
    for (const [range, button, first] of [
        ['A1', 'structure', '[data-structure-command="insertRow"]'],
        ['D1', 'format-tools-button', '#number-code'],
        ['D2', 'rule-tools-button', '[data-structure-command="addRule"]'],
    ]) {
        workbook.select(range);
        const trigger = element(button);
        const panel = element(trigger.getAttribute('aria-controls'));
        trigger.focus();
        assert.equal(key('ArrowDown', {}, trigger), true);
        assert.equal(panel.hidden, false);
        assertSameNode(document.activeElement, panel.querySelector(first));
        assert.equal(key('Escape', {}, document.activeElement), true);
        assert.equal(panel.hidden, true);
        assertSameNode(document.activeElement, trigger);
        assert.equal(element('address').value, range);
    }
});

test('palette discovery keeps the selection and offers worksheet actions, adjacent hidden rows and merge guidance', async t => {
    const initial = view();
    initial.sheets[0].layout.rowHeights = { 2: 0 };
    const workbook = await openWorkbook(t, initial, view(2));
    const { document, element, requests } = workbook;
    workbook.select('D3');
    const merge = document.querySelector('[data-structure-command="merge"]');
    const commands = workbookCommands(workbook);
    assert.equal(commands.reason(merge), 'Select at least two cells.');
    assert.equal(commands.find('AutoFit column width').description, 'Column D');
    assert.equal(commands.find('AutoFit row height').disabled, false);
    assert.equal(commands.find('Move worksheet left').disabled, true);
    assert.match(commands.find('Move worksheet left').reason, /first worksheet/);
    assert.equal(commands.find('Duplicate worksheet').disabled, false);
    assert.ok(commands.suggested.includes(commands.find('AutoFit column width').id));
    assertNoNode(document.querySelector('[role=menu], .editor-tool-panel:not([hidden])'));
    assert.equal(element('address').value, 'D3');
    assert.equal(requests.length, 1);
    commands.find('Unhide row 2').run();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'rowHeight', sheet: sheetName, range: 'D2', type: 'unhide' });
    workbook.select('D3:E4');
    const multiple = workbookCommands(workbook);
    assert.ok(multiple.suggested.includes(merge));
    assert.equal(multiple.reason(merge), undefined);
    workbook.select('B2:C3');
    assert.match(workbookCommands(workbook).reason(merge), /outside a table/);
});

test('palette navigation follows workbook names across sheets even when editing is disabled', async t => {
    const data = view();
    data.canWrite = data.canEdit = false;
    data.sheets[1].layout = { namedRanges: { Budget: 'E3:F6' } };
    const workbook = await openWorkbook(t, data);
    const { document, element, grid } = workbook;
    const commands = workbookCommands(workbook);
    assert.deepEqual(commands.items.filter(item => item.navigate).map(item => item.label), [sheetName, 'Another sheet', 'Budget']);
    assert.equal(commands.find('Duplicate worksheet').disabled, true);
    assert.equal(commands.find('AutoFit row height').disabled, true);
    commands.find('Budget').run();
    assertSameNode(document.activeElement, grid);
    assert.equal(element('sheet-picker').value, 'Another sheet');
    assert.equal(element('address').value, 'E3:F6');
    workbookCommands(workbook).find(sheetName).run();
    assert.equal(element('sheet-picker').value, sheetName);
    assert.equal(workbook.requests.length, 1);
});

test('palette worksheet commands protect pending names and use the selected sheet for moves', async t => {
    const moved = view(2);
    moved.sheets.reverse();
    const workbook = await openWorkbook(t, view(), moved);
    const { document, element, requests } = workbook;
    workbook.select('D8');
    workbookCommands(workbook).find('Rename worksheet').run();
    assertSameNode(document.activeElement, element('sheet-name'));
    element('sheet-name').value = 'New name';
    const draft = workbookCommands(workbook);
    assert.equal(draft.find('Another sheet').disabled, true);
    assert.equal(draft.find('Duplicate worksheet').disabled, true);
    assert.equal(element('sheet-name').value, 'New name');
    element('sheet-name-cancel').click();
    workbookCommands(workbook).find('Move worksheet right').run();
    await setImmediate();
    assert.deepEqual(requests[1].body.edit, { kind: 'moveSheet', sheet: sheetName, range: 'A1', type: 'right' });
    assert.equal(element('address').value, 'D8');
    assert.equal(workbookCommands(workbook).find('Move worksheet right').disabled, true);
});

test('palette focus and command discovery leave a pending formula untouched', async t => {
    const workbook = await openWorkbook(t, view());
    const { document, window, element, grid } = workbook;
    window.eval(await readAsset('editor-commands.js'));
    workbook.edit('=A2+7');
    document.querySelector('.editor-command-trigger').focus();
    document.querySelector('.editor-command-trigger').click();
    const search = document.querySelector('.editor-command-input');
    assertSameNode(document.activeElement, search);
    assert.ok(grid.hasAttribute('data-editing-cell'));
    assert.ok(grid.hasAttribute('data-can-resize'));
    assert.equal(workbookCommands(workbook).find('AutoFit column width').disabled, false);
    workbook.key('Escape', {}, search);
    element('value').focus();
    assert.equal(element('value').value, '=A2+7');
    workbook.key('Escape', {}, element('value'));
    assert.equal(element('value').value, 'Original');
    assert.equal(workbook.requests.length, 1);
});

function noteView(revision, notes) {
    const data = view(revision);
    Object.assign(data.sheets[0], { notes, canEditNotes: true });
    return data;
}

test('note corners open the clicked cell while cell clicks still follow links or select inputs', async t => {
    const data = noteView(1, { B1: 'Linked note', C1: 'Input note' });
    Object.assign(data.sheets[0].layout, {
        internalLinks: [{ address: 'B1', targetSheet: sheetName, targetAddress: 'D1' }],
        validations: [{ ranges: [{ startRow: 1, startColumn: 3, endRow: 1, endColumn: 3 }],
            minimum: 1, maximum: 3, allowBlank: true }],
    });
    const { dialog, element, window, requests } = await openWorkbook(t, data);
    const pointerClick = target => {
        for (const type of ['mousedown', 'mouseup', 'click']) {
            target.dispatchEvent(new window.MouseEvent(type, { bubbles: true, cancelable: true, detail: 1 }));
        }
    };
    const link = () => element('cell-B1');
    assert.equal(element('address').value, 'A1');
    pointerClick(link().querySelector('.note-corner'));
    assert.equal(dialog.open, true);
    assert.equal(element('note-text').value, 'Linked note');
    assert.equal(element('address').value, 'B1');
    element('structure-cancel').click();
    pointerClick(link());
    assert.equal(element('address').value, 'D1');

    const input = element('cell-C1');
    assert.ok(input.matches('.validated-input'));
    input.querySelector('.note-corner').click();
    assert.equal(dialog.open, true);
    assert.equal(element('note-text').value, 'Input note');
    assert.equal(element('address').value, 'C1');
    element('structure-cancel').click();
    pointerClick(element('cell-C1'));
    assert.equal(dialog.open, false);
    element('extend').click();
    assert.equal(element('extend').getAttribute('aria-pressed'), 'true');
    pointerClick(link().querySelector('.note-corner'));
    assert.equal(element('address').value, 'B1:C1');
    assert.equal(dialog.open, false);
    assert.equal(requests.length, 1);
});

test('cell notes on empty cells use single commands, preserve whitespace and follow server history', async t => {
    const first = '  <Check>\n\t€ & 📝  ';
    const saved = { ...noteView(2, { B1: first }), history: 'h2' };
    const edited = { ...noteView(3, { B1: 'Next' }), history: 'h3' };
    const removed = { ...noteView(4), history: 'h4' };
    const workbook = await openWorkbook(t, noteView(1), saved, edited, removed,
        { ...edited, version: 'v5', history: 'h5' }, { ...saved, version: 'v6', history: 'h6' });
    const { document, dialog, grid, element, requests } = workbook;
    workbook.select('B1');
    assert.equal(workbook.key('F2', { shiftKey: true }), true);
    assert.ok(dialog.hasAttribute('data-editor-panel'));
    assert.ok(dialog.classList.contains('note-panel'));
    assertSameNode(document.activeElement, element('note-text'));
    assert.equal(element('structure-apply').disabled, true);
    assert.equal(element('remove-note').hidden, true);
    workbook.input('name', first);
    assert.equal(element('save-status').textContent, 'Draft');
    assert.equal(warnsBeforeUnload(workbook), true);
    assert.equal(workbook.key('Enter', {}, element('note-text')), false);
    assert.equal(workbook.key('Enter', { ctrlKey: true, isComposing: true }, element('note-text')), false);
    assert.equal(workbook.key('Enter', { ctrlKey: true }, element('note-text')), true);
    await setImmediate();
    assert.deepEqual(requests[1].body, { version: 'v1', edit: { kind: 'setNote', sheet: sheetName, range: 'B1', name: first } });
    assert.equal(element('save-status').textContent, 'Saved');
    assert.equal(warnsBeforeUnload(workbook), false);
    assertSameNode(document.activeElement, grid);
    const cell = element('cell-B1');
    assert.ok(cell.matches('.has-note'));
    assert.equal(cell.textContent, '');
    assert.equal(cell.title, 'Note: ' + first);
    assert.equal(cell.getAttribute('aria-label'), 'Note: ' + first);
    assert.equal(element('value').value, '');
    assert.equal(element('value').readOnly, false);
    assert.equal(workbook.context(cell), true);
    menuItem(workbook, 'Edit note').click();
    assert.equal(element('note-text').value, first);
    assert.equal(element('structure-apply').disabled, true);
    workbook.input('name', 'Next');
    assert.equal(element('remove-note').disabled, true);
    assert.equal(workbook.key('Enter', { metaKey: true }, element('note-text')), true);
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'setNote', sheet: sheetName, range: 'B1', name: 'Next' });
    element('cell-note').click();
    element('remove-note').click();
    await setImmediate();
    assert.deepEqual(requests[3].body.edit, { kind: 'removeNote', sheet: sheetName, range: 'B1' });
    assert.equal(element('cell-B1').matches('.has-note'), false);
    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[4].body, { version: 'v4', history: 'h4', restore: 'h4' });
    assert.equal(element('cell-B1').title, 'Note: Next');
    const neighbor = element('cell-A1');
    const marker = element('cell-B1').querySelector('.note-corner');
    element('undo').click();
    await setImmediate();
    assertSameNode(element('cell-A1'), neighbor);
    assertSameNode(element('cell-B1').querySelector('.note-corner'), marker);
    assert.equal(element('cell-B1').title, 'Note: ' + first);
    assert.equal(element('cell-B1').getAttribute('aria-label'), 'Note: ' + first);
});

test('note search opens one action and drafts stay with the original cell', async t => {
    const workbook = await openWorkbook(t, noteView(1, { A1: 'Original note' }));
    const { window, document, element, dialog } = workbook;
    window.eval(await readAsset('editor-commands.js'));
    document.querySelector('.editor-command-trigger').click();
    const search = document.querySelector('.editor-command-input');
    search.value = 'note';
    search.dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.equal(element('editor-command-results').querySelectorAll('[role="option"]').length, 1);
    workbook.key('Enter', {}, search);
    const input = element('note-text');
    assertSameNode(document.activeElement, input);
    assert.equal(warnsBeforeUnload(workbook), false);
    for (const invalid of [' \n\t', 'a\x00', 'b\x7f', '\uffff', '\ud800', 'a'.repeat(4097)]) {
        workbook.input('name', invalid);
        assert.equal(input.getAttribute('aria-invalid'), 'true');
        assert.equal(element('structure-apply').disabled, true);
        workbook.submit();
    }
    workbook.input('name', 'a'.repeat(4096));
    assert.equal(element('structure-apply').disabled, false);
    workbook.select('B1');
    assert.equal(dialog.open, true);
    assert.equal(element('structure-apply').disabled, true);
    assert.match(element('structure-review').textContent, /Return to A1/);
    assert.equal(workbook.key('Enter', { ctrlKey: true }, input), true);
    workbook.submit();
    workbook.select('A1');
    assert.equal(element('structure-apply').disabled, false);
    workbook.input('name', 'Original note');
    assert.equal(warnsBeforeUnload(workbook), false);
    workbook.key('Escape', {}, input);
    workbook.select('A1:B1');
    assert.equal(element('cell-note').disabled, true);
    workbook.key('F2', { shiftKey: true });
    assert.equal(dialog.open, false);
    assert.equal(element('cell-editor').hidden, true);
    assert.equal(workbook.requests.length, 1);
});

for (const lock of ['canEditNotes', 'canWrite', 'canEdit', 'readOnly']) {
    test('projected cell notes stay viewable under ' + lock, async t => {
        const data = noteView(1, { A1: 'Imported' });
        if (lock === 'canEditNotes') data.sheets[0].canEditNotes = false;
        else if (lock === 'readOnly') data.sheets[0].readOnly = true;
        else data[lock] = false;
        const workbook = await openWorkbook(t, data);
        const { element, dialog } = workbook;
        assert.equal(element('cell-A1').getAttribute('aria-label'), 'Original. Note: Imported');
        workbook.select('B1');
        assert.equal(element('cell-note').disabled, true);
        assert.equal(workbook.context(element('cell-A1')), true);
        menuItem(workbook, 'View note').click();
        assert.equal(element('note-text').readOnly, true);
        assert.equal(element('note-text').value, 'Imported');
        assert.equal(element('structure-apply').hidden, true);
        assert.equal(element('remove-note').hidden, true);
        element('remove-note').click();
        workbook.submit();
        element('structure-cancel').click();
        workbook.key('F2', { shiftKey: true });
        assert.equal(dialog.open, true);
        assert.equal(workbook.requests.length, 1);
    });
}

test('note saves recheck the projection after flushing a cell edit', async t => {
    const refreshed = noteView(2, { A1: 'Peer note' });
    refreshed.sheets[0].cells = cells('Updated');
    const workbook = await openWorkbook(t, noteView(1), refreshed);
    workbook.edit('Updated');
    workbook.element('cell-note').click();
    workbook.input('name', 'My note');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.changes, [{ sheet: sheetName, address: 'A1', value: 'Updated' }]);
    assert.equal(workbook.requests.length, 2);
    assert.equal(workbook.element('note-text').value, 'My note');
    assert.equal(workbook.element('structure-apply').disabled, true);
    assert.equal(warnsBeforeUnload(workbook), true);
    assert.match(workbook.element('structure-message').textContent, /changed/);
});

test('a merged cell with a hidden anchor cannot expose or edit a note', async t => {
    const data = noteView(1, { A1: 'Hidden' });
    data.sheets[0].layout.rowHeights = { 1: 0 };
    data.sheets[0].layout.merges = [{ startRow: 1, startColumn: 1, endRow: 2, endColumn: 1 }];
    const workbook = await openWorkbook(t, data);
    assert.equal(workbook.element('cell-A1').matches('.has-note'), false);
    assert.equal(workbook.element('cell-note').disabled, true);
    workbook.key('F2', { shiftKey: true });
    assert.equal(workbook.dialog.open, false);
    assert.equal(workbook.requests.length, 1);
});

test('notes target the original visible address and preserve the local filter view', async t => {
    const before = noteView(1, { A2: 'Filtered out' });
    before.sheets[0].cells.push({ ...cells('Hide')[0], address: 'A2' }, { ...cells('Keep')[0], address: 'A3' });
    const after = structuredClone(before);
    after.version = 'v2';
    after.sheets[0].notes.A3 = 'Visible';
    const workbook = await openWorkbook(t, before, after);
    const { element, window } = workbook;
    workbook.select('A1:A3');
    element('filter-view').click();
    element('filter-search').value = 'Keep';
    element('filter-search').dispatchEvent(new window.Event('input'));
    element('filter-apply').click();
    assertNoNode(element('cell-A2'));
    workbook.select('A3');
    element('cell-note').click();
    workbook.input('name', 'Visible');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'setNote', sheet: sheetName, range: 'A3', name: 'Visible' });
    assert.equal(element('filter-view').getAttribute('aria-pressed'), 'true');
    assertNoNode(element('cell-A2'));
    assert.equal(element('cell-A3').title, 'Note: Visible');
    assert.equal(element('cell-A3').textContent, 'Keep');
});

test('a note can coexist with a link and a rejected edit retains the draft', async t => {
    const data = linkedView(1);
    Object.assign(data.sheets[0], { canEditNotes: true, notes: { A1: 'Old' } });
    const workbook = await openWorkbook(t, data, () => Response.json({ error: 'Note limit' }, { status: 422 }),
        () => Response.json({}, { status: 409 }));
    const { element } = workbook;
    assert.equal(element('cell-A1').title, 'Web link (Ctrl+K)\nNote: Old');
    assert.equal(element('cell-A1').textContent, 'Original');
    assert.equal(element('hyperlink').disabled, false);
    element('cell-note').click();
    workbook.input('name', 'New');
    workbook.submit();
    await setImmediate();
    assert.equal(element('note-text').value, 'New');
    assert.match(element('structure-message').textContent, /Note limit/);
    assert.equal(warnsBeforeUnload(workbook), true);
    workbook.input('name', 'Old');
    element('remove-note').click();
    await setImmediate();
    assert.match(reviewStructure(workbook), /Remove note/);
});

const webAddress = 'https://example.test/a%20b?x=1&y=two#part';
function linkedView(revision, url = webAddress, value = 'Original') {
    const data = { ...view(revision, value), history: 'h' + revision };
    const sheet = data.sheets[0];
    sheet.links = { A1: url };
    sheet.cells[0].readOnly = true;
    sheet.readOnlyRanges.push({ startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 });
    return data;
}

test('switching schemes updates the live link shortcut, help, menu and linked cells with notes', async t => {
    const data = linkedView(1);
    Object.assign(data.sheets[0], { canEditNotes: true, notes: { A1: 'Old' } });
    const workbook = await openWorkbook(t, data);
    const { document, window, element, dialog } = workbook;
    const linkShortcut = { label: 'Ctrl+Shift+K', shortcut: 'Control+Shift+K', aria: 'Control+Shift+k Meta+Shift+k' };
    window.CellBridgeCommands = { linkShortcut, isLinkShortcut: event => event.shiftKey && event.code === 'KeyK' };
    document.dispatchEvent(new window.Event('editorcommandschemechange'));
    assert.equal(element('hyperlink-shortcut').textContent, linkShortcut.label);
    assert.equal(element('hyperlink').title, 'Edit link (Ctrl+Shift+K)');
    assert.equal(element('hyperlink').getAttribute('aria-keyshortcuts'), linkShortcut.aria);
    assert.equal(element('cell-state').textContent, 'Web link · Ctrl+Shift+K');
    const cell = element('cell-A1');
    assert.equal(cell.getAttribute('aria-keyshortcuts'), linkShortcut.aria + ' Shift+F2');
    assert.equal(cell.title, 'Web link (Ctrl+Shift+K)\nNote: Old');
    assert.equal(cell.getAttribute('aria-description'), 'Web link (Ctrl+Shift+K)');
    assert.equal(workbook.context(cell), true);
    assert.equal(menuItem(workbook, 'Edit link').getAttribute('aria-keyshortcuts'), linkShortcut.shortcut);
    window.CellBridgeMenu.close(true);
    assert.equal(workbook.key('k', { ctrlKey: true }), false);
    assert.equal(workbook.key('k', { ctrlKey: true, altKey: true }), false);
    assert.equal(dialog.open, false);
    assert.equal(workbook.key('K', { code: 'KeyK', metaKey: true, shiftKey: true }), true);
    assertSameNode(document.activeElement, element('hyperlink-url'));
});

test('direct web link actions follow selection and stay out of note and link drafts', async t => {
    const data = linkedView(1);
    Object.assign(data.sheets[0], { canEditNotes: true, notes: { A1: 'Old' } });
    const workbook = await openWorkbook(t, data);
    const { element, document, dialog, grid, requests } = workbook;
    const open = element('follow-web-link');
    assert.equal(open.hidden, false);
    assert.equal(open.href, webAddress);
    assert.equal(open.target, '_blank');
    assert.ok(open.relList.contains('noopener') && open.relList.contains('noreferrer'));
    assert.equal(element('hyperlink').textContent.trim(), 'Edit');
    workbook.select('A1:B1');
    assert.equal(open.hidden, true);
    assert.equal(open.hasAttribute('href'), false);
    workbook.select('A1');
    element('cell-note').click();
    workbook.input('name', 'Draft');
    assert.equal(open.hasAttribute('href'), false);
    workbook.select('B1');
    assert.equal(element('note-text').value, 'Draft');
    assert.equal(dialog.open, true);
    assert.equal(workbook.key('Escape', {}, element('note-text')), true);
    assertSameNode(document.activeElement, grid);
    workbook.select('A1');
    assert.equal(open.href, webAddress);
    element('hyperlink').click();
    assertSameNode(document.activeElement, element('hyperlink-url'));
    assert.equal(dialog.classList.contains('note-panel'), false);
    assert.equal(element('remove-note').hidden, true);
    workbook.input('name', 'https://other.example');
    assert.equal(open.hasAttribute('href'), false);
    workbook.key('Escape', {}, element('hyperlink-url'));
    assert.equal(open.href, webAddress);
    assert.equal(requests.length, 1);
});

test('Go to follows a merged worksheet link directly and restores grid focus', async t => {
    const data = view();
    const [source, target] = data.sheets;
    source.layout.merges = [{ startRow: 1, endRow: 1, startColumn: 1, endColumn: 2 }];
    source.layout.internalLinks = [{ address: 'A1', targetSheet: target.name, targetAddress: 'C4', editable: true }];
    target.layout = {
        merges: [{ startRow: 4, endRow: 4, startColumn: 3, endColumn: 4 }],
        internalLinks: [{ address: 'C4', targetSheet: source.name, targetAddress: 'D1', editable: false }],
    };
    const { element, document, dialog, grid, requests } = await openWorkbook(t, data);
    const go = element('follow-sheet-link');
    assert.equal(go.hidden, false);
    assert.equal(go.getAttribute('aria-label'), 'Go to Another sheet!C4');
    assert.equal(element('follow-web-link').hasAttribute('href'), false);
    assert.equal(element('hyperlink').textContent.trim(), 'Edit');
    go.focus();
    go.click();
    assert.equal(dialog.open, false);
    assert.equal(element('address').value, 'C4');
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet ' + target.name);
    assertSameNode(document.activeElement, grid);
    assert.equal(element('hyperlink').textContent.trim(), 'View');
    assert.equal(go.hidden, false);
    go.click();
    assert.equal(element('address').value, 'D1');
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet ' + source.name);
    assert.equal(go.hidden, true);
    assert.equal(requests.length, 1);
});

test('web links use explicit actions and server history while linked cell content stays locked', async t => {
    const next = 'http://example.test/next';
    const workbook = await openWorkbook(t, view(), linkedView(2), linkedView(3, next),
        { ...view(4), history: 'h4' }, linkedView(5, next), { ...view(6), history: 'h6' });
    const { document, dialog, grid, element, requests } = workbook;
    assert.equal(workbook.key('k', { ctrlKey: true }), true);
    assertSameNode(document.activeElement, element('hyperlink-url'));
    assert.ok(dialog.hasAttribute('data-editor-panel'));
    assert.equal(element('structure-apply').disabled, true);
    workbook.input('name', webAddress);
    assert.equal(element('open-hyperlink').hasAttribute('href'), false);
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[1].body, { version: 'v1', edit: { kind: 'setHyperlink', sheet: sheetName, range: 'A1', name: webAddress } });
    assert.equal(dialog.open, false);
    assertSameNode(document.activeElement, grid);
    assert.equal(element('value').readOnly, true);
    const cell = element('cell-A1');
    assert.ok(cell.matches('.external-link'));
    assertNoNode(cell.querySelector('a'));
    cell.click();
    assert.equal(dialog.open, false);
    assert.equal(workbook.context(cell), true);
    menuItem(workbook, 'Edit link').click();
    const open = element('open-hyperlink');
    assert.equal(open.href, webAddress);
    assert.equal(open.target, '_blank');
    assert.ok(open.relList.contains('noopener') && open.relList.contains('noreferrer'));
    assert.equal(element('hyperlink-url').value, webAddress);
    assert.equal(element('structure-apply').disabled, true);
    workbook.input('name', next);
    assert.equal(open.hasAttribute('href'), false);
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'setHyperlink', sheet: sheetName, range: 'A1', name: next });
    element('hyperlink').click();
    assert.equal(open.href, next);
    element('remove-hyperlink').click();
    await setImmediate();
    assert.deepEqual(requests[3].body.edit, { kind: 'removeHyperlink', sheet: sheetName, range: 'A1' });
    assert.equal(element('value').readOnly, false);
    assert.equal(element('cell-A1').textContent, 'Original');
    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[4].body, { version: 'v4', history: 'h4', restore: 'h4' });
    assert.ok(element('cell-A1').matches('.external-link'));
    element('redo').click();
    await setImmediate();
    assert.deepEqual(requests[5].body, { version: 'v5', history: 'h5', restore: 'h5' });
    assert.equal(element('cell-A1').matches('.external-link'), false);
});

for (const lock of ['canWrite', 'canEdit', 'readOnly']) {
    test('web link can be viewed but never changed under ' + lock, async t => {
        const data = linkedView(1);
        if (lock === 'readOnly') data.sheets[0].readOnly = true;
        else data[lock] = false;
        const workbook = await openWorkbook(t, data);
        const { element, dialog, requests, document, grid } = workbook;
        assert.equal(element('follow-web-link').href, webAddress);
        assert.equal(element('hyperlink').textContent.trim(), 'View');
        workbook.select('B1');
        assert.equal(element('hyperlink').disabled, true);
        assert.equal(workbook.context(element('cell-A1')), true);
        menuItem(workbook, 'View link').click();
        assert.equal(element('hyperlink-url').readOnly, true);
        assert.equal(element('open-hyperlink').href, webAddress);
        assert.equal(element('remove-hyperlink').hidden, true);
        assert.equal(element('structure-apply').hidden, true);
        element('remove-hyperlink').click();
        workbook.submit();
        assert.equal(workbook.key('Escape', {}, element('hyperlink-url')), true);
        assert.equal(dialog.open, false);
        assertSameNode(document.activeElement, grid);
        assert.equal(element('open-hyperlink').hasAttribute('href'), false);
        assert.equal(workbook.key('k', { metaKey: true }), true);
        assert.equal(dialog.open, true);
        assert.equal(requests.length, 1);
    });
}

test('only supported web addresses from the projection can be opened', async t => {
    const unsafe = ['javascript:alert(1)', 'data:text/html,test', 'file:///test', '//example.test', 'https:///bad',
        'http://user:pass@host.test', 'https://@host.test', 'https://a\\b', 'https://a b', 'https://a/%',
        'https://a:70000', 'https://a/\u202etest', 'https://a/' + 'b'.repeat(4096)];
    const data = view(1, webAddress);
    const sheet = data.sheets[0];
    sheet.links = { A2: webAddress };
    for (const [index, url] of unsafe.entries()) {
        const address = 'B' + (index + 1);
        sheet.cells.push({ ...cells('Label')[0], address, readOnly: true });
        sheet.links[address] = url;
    }
    const workbook = await openWorkbook(t, data);
    const { element, dialog, document, requests } = workbook;
    assertNoNode(document.querySelector('.external-link'));
    for (const selection of ['A1:A2', 'A2', 'B1']) {
        workbook.select(selection);
        assert.equal(element('hyperlink').disabled, true);
        assert.equal(element('follow-web-link').hasAttribute('href'), false);
        workbook.key('k', { ctrlKey: true });
        assert.equal(dialog.open, false);
    }
    workbook.select('A1');
    workbook.key('ContextMenu');
    menuItem(workbook, 'Add link').click();
    assert.equal(element('hyperlink-url').value, '');
    for (const url of unsafe) {
        workbook.input('name', url);
        assert.equal(element('structure-apply').disabled, true);
        assert.equal(element('hyperlink-url').getAttribute('aria-invalid'), 'true');
        assert.equal(element('open-hyperlink').hasAttribute('href'), false);
        workbook.submit();
    }
    workbook.input('name', webAddress);
    workbook.select('D5');
    assert.equal(dialog.open, true);
    assert.equal(element('structure-apply').disabled, true);
    workbook.submit();
    assert.equal(requests.length, 1);
});

test('a web link flushes pending content first and preserves its draft on save failure', async t => {
    const delayed = Promise.withResolvers();
    const workbook = await openWorkbook(t, view(), () => delayed.promise, view(2, 'Edited'), linkedView(3, webAddress, 'Edited'));
    const { element, requests, dialog } = workbook;
    workbook.edit('Edited');
    element('hyperlink').click();
    workbook.input('name', webAddress);
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[1].body.changes, [{ sheet: sheetName, address: 'A1', value: 'Edited' }]);
    assert.equal(element('structure-apply').disabled, true);
    workbook.key('Escape', {}, element('hyperlink-url'));
    assert.equal(dialog.open, true);
    delayed.resolve(Response.json({ error: 'Try again' }, { status: 422 }));
    await setImmediate();
    assert.equal(requests.length, 2);
    assert.equal(element('hyperlink-url').value, webAddress);
    assert.match(element('structure-message').textContent, /Try again/);
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[3].body, { version: 'v2', edit: { kind: 'setHyperlink', sheet: sheetName, range: 'A1', name: webAddress } });
    assert.equal(dialog.open, false);
});

test('a changed cell after a preliminary save cannot receive the earlier web link', async t => {
    const workbook = await openWorkbook(t, view(), view(2, 'Different'));
    workbook.edit('Edited');
    workbook.element('hyperlink').click();
    workbook.input('name', webAddress);
    workbook.submit();
    await setImmediate();
    assert.equal(workbook.requests.length, 2);
    assert.equal(workbook.element('structure-apply').disabled, true);
    assert.match(workbook.element('structure-message').textContent, /changed/);
});

test('a rejected web link edit retains the draft and a removal conflict records the correct recovery action', async t => {
    const workbook = await openWorkbook(t, linkedView(1),
        () => Response.json({ error: 'Unsupported link' }, { status: 422 }), () => Response.json({}, { status: 409 }));
    const { element, dialog, requests } = workbook;
    element('hyperlink').click();
    workbook.input('name', 'https://other.test/');
    workbook.submit();
    await setImmediate();
    assert.equal(dialog.open, true);
    assert.equal(element('hyperlink-url').value, 'https://other.test/');
    assert.match(element('structure-message').textContent, /Unsupported link/);
    assert.equal(element('open-hyperlink').hasAttribute('href'), false);
    workbook.input('name', webAddress);
    element('remove-hyperlink').click();
    await setImmediate();
    assert.equal(element('open-hyperlink').hasAttribute('href'), false);
    assert.equal(element('remove-hyperlink').disabled, true);
    assert.match(reviewStructure(workbook), /Remove link/);
    assert.equal(requests.length, 3);
});

test('a web link never overrides internal navigation or a merged cell', async t => {
    const data = linkedView(1);
    const sheet = data.sheets[0];
    sheet.layout.internalLinks = [{ address: 'A1', targetSheet: sheet.name, targetAddress: 'D1' }];
    sheet.layout.merges = [{ startRow: 1, startColumn: 4, endRow: 1, endColumn: 5 }];
    sheet.cells.push({ ...cells('Merged')[0], address: 'D1' });
    sheet.links.D1 = webAddress;
    const workbook = await openWorkbook(t, data);
    const { element } = workbook;
    assert.equal(element('hyperlink').disabled, true);
    assert.equal(workbook.key('Enter'), true);
    assert.equal(element('address').value, 'D1');
    assert.equal(element('hyperlink').disabled, true);
    assertNoNode(workbook.document.querySelector('.external-link'));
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

test('a populated validation input can receive a web link or a worksheet link', async t => {
    const initial = view(1, 'Approved');
    initial.sheets[0].layout.validations = [{
        ranges: [{ startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 }],
        choices: ['Approved', 'Pending'], allowBlank: false
    }];
    const saved = linkedView(2, webAddress, 'Approved');
    saved.sheets[0].layout.validations = initial.sheets[0].layout.validations;
    const workbook = await openWorkbook(t, initial, saved);
    workbook.element('hyperlink').click();
    assert.equal(workbook.element('hyperlink-kind').disabled, false);
    workbook.input('name', webAddress);
    workbook.submit();
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit,
        { kind: 'setHyperlink', sheet: sheetName, range: 'A1', name: webAddress });
    assert.equal(workbook.element('value').readOnly, true);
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
