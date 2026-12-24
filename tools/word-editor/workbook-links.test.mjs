import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'editor-commands.js', 'workbook-client.js', 'workbook-summary.js',
    'workbook-charts.js', 'editor-session.js', 'editor-menu.js', 'workbook.js',
].map(name => readFile(new URL(name, assets), 'utf8')));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const targetSheet = "Field log's!";
const merge = { startRow: 4, endRow: 4, startColumn: 1, endColumn: 2 };
const cell = (address, value, readOnly = false) => ({ address, value, readOnly, formula: null, rawType: 'string' });
const sheet = (name, cells, layout) => ({ name, cells, layout, readOnly: false, readOnlyRanges: [] });
function view(version, destination) {
    const internalLinks = destination ? [{ address: 'A4', targetSheet, targetAddress: destination, editable: true }] : [];
    return {
        version: 'v' + version, name: 'Links', csrfToken: 'token', canEdit: true, canWrite: true,
        sheets: [
            sheet('Overview', [cell('A1', 'Start'), cell('A4', 'Log', !!destination)], { merges: [merge], internalLinks }),
            sheet(targetSheet, [], { merges: [merge], rowHeights: { 3: 0 }, columnWidths: { 4: 0 } }),
        ],
        ...(version > 1 && { history: 'h' + version }),
    };
}

async function openWorkbook(t, ...responses) {
    const url = '/api/workbooks/' + id;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
    const { document, Event, KeyboardEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, { clientWidth: { value: 1650 }, clientHeight: { value: 300 } });
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    window.TextEncoder = TextEncoder;
    window.HTMLDialogElement.prototype.showModal = function () {
        assert.equal(this.id, 'editor-recovery');
        this.open = true;
    };
    window.ResizeObserver = class { observe() {} disconnect() {} };
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.Element.prototype.getClientRects = function () {
        return this.closest('[hidden], [inert]') ? [] : [new window.DOMRect(0, 0, 32, 32)];
    };
    const requests = [];
    window.fetch = async (_, { body }) => {
        requests.push(body && JSON.parse(body));
        const response = responses.shift();
        assert.ok(response, 'Unexpected workbook request');
        return response instanceof Response ? response : Response.json(response);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('address').value, 'A1', element('notice-text').textContent);
    function input(id, value) {
        const field = element(id);
        assert.ok(!field.disabled && !field.closest('[hidden]'), id);
        field.value = value;
        field.dispatchEvent(new Event('input', { bubbles: true }));
    }
    function key(key, modifiers = {}, target = grid) {
        return !target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers }));
    }
    const dialog = element('structure-dialog');
    return {
        window, element, document, dialog, grid, requests, input, key,
        select(range) {
            const box = element('address');
            box.focus();
            box.value = range;
            key('Enter', {}, box);
        },
        async apply() {
            assert.equal(element('structure-apply').disabled, false);
            element('structure-apply').click();
            await setImmediate();
        },
        dirty: () => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })),
        recovery() {
            dialog.querySelector('button[aria-controls="editor-recovery"]').click();
            assert.ok(element('editor-recovery').open);
            return element('editor-recovery').querySelector('textarea').value;
        },
    };
}

test('worksheet links on merged anchors use the link shortcut, menu, single-cell edits and server history', async t => {
    const { element, document, window, dialog, select, key, input, requests, apply } = await openWorkbook(t,
        view(1), view(2, 'A4'), view(3, 'C8'), view(4), view(5, 'C8'));
    select('A4');
    assert.ok(key('k', { ctrlKey: true }));
    assert.ok(dialog.hasAttribute('data-editor-panel'));
    assert.equal(element('hyperlink-kind').value, 'internal');
    assert.equal(element('hyperlink-kind').disabled, true);
    assert.equal(element('hyperlink-url').disabled, true);
    assert.equal(document.activeElement, element('hyperlink-address'));
    input('hyperlink-sheet', targetSheet);
    input('hyperlink-address', '$a$4');
    await apply();
    const command = { kind: 'setInternalLink', sheet: 'Overview', range: 'A4', link: { sheet: targetSheet, address: 'A4' } };
    assert.deepEqual(requests[1], { version: 'v1', edit: command });
    assert.equal(dialog.open, false);
    assert.equal(element('value').readOnly, true);
    assert.equal(element('hyperlink').getAttribute('aria-label'), 'Edit link');
    assert.ok(element('hyperlink').classList.contains('has-link'));
    window.localStorage.setItem('cellbridge.shortcuts', 'modern');
    window.dispatchEvent(new window.StorageEvent('storage', { key: 'cellbridge.shortcuts' }));
    const anchor = element('cell-A4');
    assert.match(anchor.getAttribute('aria-keyshortcuts'), /Enter Control\+Shift\+k Meta\+Shift\+k/);
    assert.match(element('cell-state').textContent, /Worksheet link .*Ctrl\+Shift\+K/);
    assert.ok(key('K', { shiftKey: true, metaKey: true }));
    assert.equal(element('hyperlink-sheet').value, targetSheet);
    assert.equal(element('hyperlink-address').value, 'A4');
    assert.equal(element('structure-apply').disabled, true);
    input('hyperlink-address', 'c8');
    assert.equal(element('open-internal-link').disabled, true);
    assert.equal(element('remove-hyperlink').disabled, true);
    await apply();
    assert.deepEqual(requests[2].edit, { ...command, link: { sheet: targetSheet, address: 'C8' } });
    select('A1');
    element('cell-A4').dispatchEvent(new window.MouseEvent('contextmenu', { bubbles: true, cancelable: true, button: 2 }));
    const item = document.querySelector('[role="menuitem"][aria-label="Edit link"]');
    assert.equal(item.getAttribute('aria-keyshortcuts'), 'Control+Shift+K');
    item.click();
    assert.equal(element('hyperlink-address').value, 'C8');
    element('remove-hyperlink').click();
    await setImmediate();
    assert.deepEqual(requests[3].edit, { kind: 'removeInternalLink', sheet: 'Overview', range: 'A4' });
    assert.equal(element('cell-A4').textContent, 'Log');
    assert.equal(element('value').readOnly, false);
    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[4], { version: 'v4', history: 'h4', restore: 'h4' });
    assert.ok(key('Enter'));
    assert.equal(element('sheet-picker').value, targetSheet);
    assert.equal(element('address').value, 'C8');
});

test('new links offer web or worksheet targets and reject hidden cells, merged interiors and ranges', async t => {
    const { element, dialog, input, select, dirty, requests, apply } = await openWorkbook(t, view(1), view(2));
    element('hyperlink').click();
    assert.equal(element('hyperlink-kind').value, 'web');
    input('hyperlink-kind', 'internal');
    assert.ok(dirty());
    input('hyperlink-sheet', targetSheet);
    for (const value of ['A1:C2', 'Other!B1', 'DX10001', 'DY1', 'D6', 'A3', 'B4']) {
        input('hyperlink-address', value);
        assert.equal(element('structure-apply').disabled, true, value);
        assert.equal(element('hyperlink-address').getAttribute('aria-invalid'), 'true');
    }
    assert.match(element('hyperlink-error').textContent, /A4/);
    input('hyperlink-address', 'DX10000');
    select('C2');
    assert.ok(dialog.open);
    assert.equal(element('structure-apply').disabled, true);
    assert.equal(requests.length, 1);
    select('A1');
    await apply();
    assert.deepEqual(requests[1].edit, {
        kind: 'setInternalLink', sheet: 'Overview', range: 'A1', link: { sheet: targetSheet, address: 'DX10000' },
    });
});

test('changing only the sheet preserves the cell and reverting restores saved actions', async t => {
    const { window, element, select, input, requests, dirty, apply } = await openWorkbook(t, view(1, 'A4'), view(2));
    select('A4');
    element('hyperlink').click();
    input('hyperlink-address', '$a$4');
    element('hyperlink-address').dispatchEvent(new window.Event('change', { bubbles: true }));
    assert.equal(dirty(), false);
    assert.equal(element('remove-hyperlink').disabled, false);
    input('hyperlink-sheet', 'Overview');
    assert.ok(dirty() && element('remove-hyperlink').disabled);
    await apply();
    assert.deepEqual(requests[1].edit, {
        kind: 'setInternalLink', sheet: 'Overview', range: 'A4', link: { sheet: 'Overview', address: 'A4' },
    });
});

test('navigation-only links have no write actions and can still be followed from the panel', async t => {
    const initial = view(1, 'A4');
    delete initial.sheets[0].layout.internalLinks[0].editable;
    const { element, dialog, select, key, grid, requests } = await openWorkbook(t, initial);
    select('A4');
    assert.ok(key('k', { metaKey: true }));
    assert.equal(element('structure-heading').textContent, 'View link');
    assert.ok(element('structure-apply').hidden && element('remove-hyperlink').hidden);
    assert.ok(element('hyperlink-sheet').disabled && element('hyperlink-address').readOnly);
    assert.equal(element('open-hyperlink').hasAttribute('href'), false);
    element('open-internal-link').click();
    assert.equal(dialog.open, false);
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet ' + targetSheet);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A4');
    assert.equal(requests.length, 1);
});

test('a changed worksheet destination after a preliminary save blocks a stale edit', async t => {
    const saved = view(2, 'C7');
    saved.sheets[0].cells[0].value = 'New';
    const { element, dialog, input, select, requests, dirty, apply } = await openWorkbook(t, view(1, 'A4'), saved);
    element('value').focus();
    input('value', 'New');
    select('A4');
    element('hyperlink').click();
    input('hyperlink-address', 'C8');
    await apply();
    assert.deepEqual(requests[1].changes, [{ sheet: 'Overview', address: 'A1', value: 'New' }]);
    assert.equal(requests.length, 2);
    assert.ok(dialog.open && dirty());
    assert.match(element('structure-message').textContent, /cell changed/);
    assert.equal(element('hyperlink-address').value, 'C8');
    assert.ok(element('structure-apply').disabled && element('remove-hyperlink').disabled);
});

for (const remove of [false, true]) {
    test('recovery records the exact worksheet link ' + (remove ? 'removal' : 'destination'), async t => {
        const { element, select, input, dirty, apply, recovery } = await openWorkbook(t,
            view(1, 'A4'), Response.json({}, { status: 409 }));
        select('A4');
        element('hyperlink').click();
        assert.equal(dirty(), false);
        if (remove) {
            element('remove-hyperlink').click();
            await setImmediate();
        } else {
            input('hyperlink-address', 'B6');
            assert.ok(dirty());
            await apply();
        }
        assert.ok(element('remove-hyperlink').disabled && element('open-internal-link').disabled);
        assert.equal(recovery(), 'Overview · A4\n' + (remove ? 'Remove' : 'Set') + ' worksheet link\n' +
            targetSheet + '!' + (remove ? 'A4' : 'B6'));
    });
}
