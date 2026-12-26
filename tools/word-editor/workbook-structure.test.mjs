import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'workbook-client.js', 'workbook-charts.js', 'editor-session.js',
    'editor-menu.js', 'workbook.js',
].map(readAsset));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const sheetName = 'Sales figures';
const tableRange = { startRow: 2, startColumn: 2, endRow: 4, endColumn: 3 };
const cells = value => [{ address: 'A1', value, formula: null, rawType: 'string', readOnly: false }];
const view = (revision = 1, value = 'Original') => ({
    name: 'Planning', canWrite: true, canEdit: true, version: 'v' + revision,
    csrfToken: 'token-' + revision, mergeScope: 'same-sheet',
    sheets: [{ name: sheetName, readOnly: false, cells: cells(value), readOnlyRanges: [], layout: {
        tables: [{ range: tableRange, name: 'Sales', header: true, style: null, showRowStripes: true }],
        tableInputs: [{ ...tableRange, startRow: 3 }],
    } }, { name: 'Another sheet', readOnly: false, cells: [], readOnlyRanges: [] }],
});

async function openWorkbook(t, initial, ...responses) {
    const url = '/api/workbooks/' + id;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    closeAfterTest(t, window);
    const { document, Event, KeyboardEvent, PointerEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    let captured;
    grid.setPointerCapture = id => { captured = id; };
    grid.hasPointerCapture = id => id === captured;
    grid.releasePointerCapture = () => { captured = undefined; };
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} disconnect() {} };
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.Element.prototype.getClientRects = function () {
        if (!this.isConnected || this.closest('[hidden], [inert]')) return [];
        return [new window.DOMRect(0, 0, 32, 32)];
    };
    // Routine structure commands must stay non-modal.
    window.HTMLDialogElement.prototype.showModal = function () {
        assert.ok(['editor-recovery', 'editor-command-panel'].includes(this.id), this.id);
        this.open = true;
    };
    window.HTMLDialogElement.prototype.close = function () {
        this.open = false;
        this.dispatchEvent(new Event('close'));
    };
    const dialog = element('structure-dialog');
    const inspector = element('worksheet-inspector');
    const requests = [];
    let peerVersion = initial.version;
    if (initial.presenceScope) Object.assign(window, { setTimeout, clearTimeout });
    window.fetch = async (target, { method, headers, body }) => {
        const path = new URL(target, window.location.href).pathname;
        if (path === url + '/presence') return Response.json({ version: peerVersion, canWrite: true, collaborators: [] });
        assert.equal(path, url);
        requests.push({ method, token: headers.get('X-CellBridge-CSRF'), body: body && JSON.parse(body) });
        if (requests.length === 1) return Response.json(initial);
        const reply = responses[requests.length - 2];
        assert.ok(reply, 'Unexpected workbook request');
        return typeof reply === 'function' ? reply() : Response.json(reply);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.ok(element('address').value, element('notice-text').textContent);
    const change = (field, value) => {
        field.value = value;
        field.dispatchEvent(new Event('change', { bubbles: true }));
    };
    return {
        window, element, document, dialog, inspector, grid, requests, change,
        reportPeerVersion(version) { peerVersion = version; },
        pointer(target, type, x, y, options = {}) {
            target.dispatchEvent(new PointerEvent(type, {
                pointerId: 1, isPrimary: true, buttons: ['pointerdown', 'pointermove'].includes(type) ? 1 : 0,
                clientX: x, clientY: y, bubbles: true, cancelable: true, ...options,
            }));
        },
        context(target) {
            return !target.dispatchEvent(new window.MouseEvent('contextmenu', {
                bubbles: true, cancelable: true, button: 2, clientX: 120, clientY: 80,
            }));
        },
        key(key, modifiers = {}, target = grid) {
            return !target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers }));
        },
        select(range) {
            const name = element('address');
            name.focus();
            name.value = range;
            name.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
        },
        clickCommand(kind) {
            const button = document.querySelector(`[data-structure-command="${kind}"]`);
            assert.ok(button, `Missing structure command button for ${kind}`);
            const panel = button.closest('.editor-tool-panel');
            const opener = panel && document.querySelector(`button[data-tool-panel][aria-controls="${panel.id}"]`);
            const tab = (opener ?? button).closest('.editor-tab-panel');
            if (tab?.hidden) element(tab.getAttribute('aria-labelledby')).click();
            if (panel?.hidden) {
                assert.ok(opener, `Missing panel opener for #${panel.id}`);
                assert.equal(opener.disabled, false, `Panel opener #${opener.id} is disabled`);
                opener.click();
                assert.equal(panel.hidden, false);
            }
            assert.equal(button.disabled, false, `Structure command ${kind} is disabled`);
            button.click();
        },
        open(kind) {
            this.clickCommand(kind);
            if (kind === 'addRule') assert.equal(inspector.hidden, false);
            else assert.equal(dialog.open, true);
        },
        input(name, value) {
            const field = (inspector.hidden ? dialog : inspector).querySelector(`fieldset:not([hidden]) [name="${name}"]:enabled`);
            assert.ok(field, name);
            if (field.type === 'checkbox') {
                if (field.checked !== value) field.click();
            } else {
                change(field, value);
            }
        },
        edit(value) {
            const input = element('value');
            input.focus();
            input.value = value;
            input.dispatchEvent(new Event('input'));
        },
        submit() {
            const prefix = inspector.hidden ? 'structure' : 'inspector';
            element(prefix + '-form').requestSubmit(element(prefix + '-apply'));
        },
    };
}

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
        assert.equal(workbook.document.activeElement, grid);
        assert.equal(workbook.element('cell-A1'), null);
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
    assert.equal(grid.querySelector('.axis-actions[tabindex="0"]'), null);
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
    assert.equal(document.activeElement, element('address'));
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
    await setImmediate();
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
    assert.equal(element('cell-B1').closest('.frozen-row'), null);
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

function warnsBeforeUnload({ window }) {
    const event = new window.Event('beforeunload', { cancelable: true });
    window.dispatchEvent(event);
    return event.defaultPrevented;
}

function reviewStructure(workbook, container = workbook.dialog) {
    const action = recoveryAction(container);
    assert.ok(action, 'Review local edits is available');
    action.click();
    const recovery = workbook.element('editor-recovery');
    const result = recovery.querySelector('textarea').value;
    recovery.close();
    return result;
}

function recoveryAction(container) {
    return container.querySelector('button[aria-controls="editor-recovery"]:not([hidden] *)');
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
    assert.equal(workbook.document.activeElement, workbook.element('grid'));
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
    assert.equal(document.activeElement, grid);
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
    assert.equal(document.activeElement, input);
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
    assert.equal(document.activeElement, element('sheets').children[0]);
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
    assert.equal(document.activeElement, element('sheets').children[1]);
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
    assert.equal(document.activeElement, added);
    assert.equal(workbook.key('F10', { shiftKey: true }, added), true);
    assert.equal(document.querySelector('[role=menu]').getAttribute('aria-label'), 'Actions for Sheet1');
    workbook.key('Escape', {}, document.activeElement);
    assert.equal(document.activeElement, added);
    assert.equal(workbook.context(added), true);
    const deleteItem = () => document.querySelector('[role=menuitem][aria-label="Delete worksheet"]');
    deleteItem().click();
    assert.equal(workbook.dialog.open, true);
    assert.ok(workbook.dialog.hasAttribute('data-editor-panel'));
    assert.equal(element('structure-selection').textContent, 'Sheet1');
    assert.match(element('structure-help').textContent, /all its contents/);
    assert.equal(document.activeElement, element('structure-cancel'));
    workbook.key('Escape', {}, document.activeElement);
    assert.equal(requests.length, 2);
    assert.equal(document.activeElement, added);

    element('sheet-menu').click();
    assert.equal(element('sheet-menu').getAttribute('aria-expanded'), 'true');
    deleteItem().click();
    assert.equal(requests.length, 2);
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'deleteSheet', sheet: 'Sheet1', range: 'A1' });
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Another sheet');
    assert.equal(document.activeElement, element('sheets').children[1]);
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
    assert.equal(document.activeElement, input);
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

function scores() {
    const workbook = view();
    delete workbook.sheets[0].layout.tables;
    delete workbook.sheets[0].layout.tableInputs;
    workbook.sheets[0].cells = Object.entries({ A1: 'Name', B1: 'Score', A2: 'Ada', B2: '20', A3: 'Ben', B3: '10' })
        .map(([address, value]) => ({ ...cells(value)[0], address, rawType: address[0] === 'B' && address !== 'B1' ? 'number' : 'string' }));
    return workbook;
}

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
        assert.equal(workbook.document.activeElement, workbook.element('grid'));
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

function menuItem(workbook, label) {
    const item = [...workbook.document.querySelectorAll('[role="menu"] [role="menuitem"]')]
        .find(item => item.getAttribute('aria-label') === label);
    assert.ok(item, label);
    return item;
}

function workbookCommands({ document, window }) {
    const detail = { items: [], suggested: [], origin: document.activeElement };
    document.dispatchEvent(new window.CustomEvent('editorcommands', { detail }));
    assert.equal(new Set(detail.items.map(item => item.id)).size, detail.items.length);
    return { ...detail, find: label => detail.items.find(item => item.label === label) };
}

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
        assert.equal(document.activeElement, panel.querySelector(first));
        assert.equal(key('Escape', {}, document.activeElement), true);
        assert.equal(panel.hidden, true);
        assert.equal(document.activeElement, trigger);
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
    assert.equal(document.querySelector('[role=menu], .editor-tool-panel:not([hidden])'), null);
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
    assert.equal(document.activeElement, grid);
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
    assert.equal(document.activeElement, element('sheet-name'));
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
    assert.equal(document.activeElement, search);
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
    assert.equal(document.activeElement, element('note-text'));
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
    assert.equal(document.activeElement, grid);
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
    assert.equal(element('cell-A1'), neighbor);
    assert.equal(element('cell-B1').querySelector('.note-corner'), marker);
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
    assert.equal(document.activeElement, input);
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
    assert.equal(element('cell-A2'), null);
    workbook.select('A3');
    element('cell-note').click();
    workbook.input('name', 'Visible');
    workbook.submit();
    await setImmediate();
    assert.deepEqual(workbook.requests[1].body.edit, { kind: 'setNote', sheet: sheetName, range: 'A3', name: 'Visible' });
    assert.equal(element('filter-view').getAttribute('aria-pressed'), 'true');
    assert.equal(element('cell-A2'), null);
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
    assert.equal(document.activeElement, element('hyperlink-url'));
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
    assert.equal(document.activeElement, grid);
    workbook.select('A1');
    assert.equal(open.href, webAddress);
    element('hyperlink').click();
    assert.equal(document.activeElement, element('hyperlink-url'));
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
    assert.equal(document.activeElement, grid);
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
    assert.equal(document.activeElement, element('hyperlink-url'));
    assert.ok(dialog.hasAttribute('data-editor-panel'));
    assert.equal(element('structure-apply').disabled, true);
    workbook.input('name', webAddress);
    assert.equal(element('open-hyperlink').hasAttribute('href'), false);
    workbook.submit();
    await setImmediate();
    assert.deepEqual(requests[1].body, { version: 'v1', edit: { kind: 'setHyperlink', sheet: sheetName, range: 'A1', name: webAddress } });
    assert.equal(dialog.open, false);
    assert.equal(document.activeElement, grid);
    assert.equal(element('value').readOnly, true);
    const cell = element('cell-A1');
    assert.ok(cell.matches('.external-link'));
    assert.equal(cell.querySelector('a'), null);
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
        assert.equal(document.activeElement, grid);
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
    assert.equal(document.querySelector('.external-link'), null);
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
    assert.equal(workbook.document.querySelector('.external-link'), null);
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
        assert.equal(document.activeElement, grid);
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
    assert.equal(document.activeElement, grid);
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
    assert.equal(document.activeElement, grid);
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
    assert.equal(document.activeElement, grid);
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
    assert.equal(document.activeElement, grid);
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
    assert.equal(document.activeElement, element('cell-editor'));
    assert.equal(element('cell-editor').value, 'Price');
    workbook.key('Escape', {}, element('cell-editor'));
    assert.equal(workbook.context(element('cell-D6')), true);
    assert.equal(element('address').value, 'D6');
    assert.equal(document.querySelector('[role="menuitem"][aria-label="Merge cells"]'), null);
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
    assert.equal(document.querySelector('[role="menu"]'), null);
    assert.equal(document.activeElement, grid);
    const row = document.querySelector('.row-header[data-row="3"] button');
    row.focus();
    assert.equal(workbook.key('ContextMenu', {}, row), true);
    assert.equal(element('address').value, 'B3:B4');
    menuItem(workbook, 'Set row height').click();
    assert.equal(document.activeElement, element('structure-size'));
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
    assert.equal(document.activeElement, element('structure-size'));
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
    assert.equal(document.querySelector('[role="menu"]'), null);
    assert.equal(document.activeElement, editor);
    assert.equal(editor.value, 'Draft');
    assert.equal(element('address').value, 'A1');
    assert.equal(workbook.requests.length, 1);
});

test('a worksheet switch dismisses the menu before a captured command can run', async t => {
    const workbook = await openWorkbook(t, view());
    workbook.key('ContextMenu');
    const clear = menuItem(workbook, 'Clear contents');
    workbook.document.querySelector('#sheets button:nth-child(2)').click();
    assert.equal(workbook.document.querySelector('[role="menu"]'), null);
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
    assert.equal(workbook.document.querySelector('[role="menu"]'), null);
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
    assert.equal(workbook.document.querySelector('[role="menuitem"][aria-label="Next input"]'), null);
    workbook.key('Escape', {}, workbook.document.activeElement);
    assert.equal(workbook.document.querySelector('[role="menu"]'), null);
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
    assert.equal(document.querySelector('[role="menuitem"][aria-label="Next input"]'), null);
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

function headerView(revision = 1, title = 'Price') {
    const data = view(revision);
    data.sheets[0].layout.tables[0].editableHeaders = ['B2'];
    data.sheets[0].cells.push({ ...cells(title)[0], address: 'B2', readOnly: true },
        { ...cells('Rich text')[0], address: 'C2', readOnly: true });
    if (revision > 1) data.history = 'h' + revision;
    return data;
}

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
    assert.equal(document.activeElement, input);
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
    assert.equal(document.activeElement, input);
    assert.match(search('replace calculated column').textContent, /Replace calculated column with valuesCalculated column/);
    assert.match(search('banded rows').textContent, /Hide banded rowsTable style/);
    workbook.key('Escape', {}, input);
    workbook.select('B2:C4');
    workbook.key('q', { altKey: true });
    assert.match(search('replace calculated column').textContent, /Select one data cell/);
    assert.match(search('rename table').textContent, /Rename tableProperties/);
    workbook.key('Enter', {}, input);
    assert.equal(document.activeElement, element('structureRenameTableName'));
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
    assert.equal(workbook.document.activeElement, editor);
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
    assert.equal(workbook.document.activeElement, editor);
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
    assert.equal(workbook.document.activeElement, editor);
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
    assert.equal(workbook.document.querySelector('[role="menu"]'), null);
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
    assert.equal(document.activeElement, editor);
    assert.equal(editor.hidden, false);
    assert.equal(select().getAttribute('aria-pressed'), 'false');

    editor.value = 'Committed draft';
    editor.dispatchEvent(new window.Event('input', { bubbles: true }));
    for (const detail of [1, 2]) plot().dispatchEvent(new window.MouseEvent('click', { bubbles: true, detail }));
    assert.equal(editor.hidden, true);
    assert.equal(element('cell-A1').textContent, 'Committed draft');
    assert.equal(element('address').value, 'A1');
    assert.equal(document.activeElement, select());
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
    assert.equal(dialog.querySelector('input[name="name"]:enabled'), null);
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
    assert.equal(document.activeElement, element('address'));
    await setImmediate();

    page.open('rowHeight');
    page.input('size', '22');
    page.select('C3');
    assert.equal(document.activeElement, grid);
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
    assert.equal(document.activeElement, element('address'));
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
