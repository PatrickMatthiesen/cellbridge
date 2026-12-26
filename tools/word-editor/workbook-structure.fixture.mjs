import assert from 'node:assert/strict';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'workbook-client.js', 'workbook-charts.js', 'editor-session.js',
    'editor-menu.js', 'workbook.js',
].map(readAsset));
export const id = '19e24826-d120-4747-9e4b-c67676760c17';
export const sheetName = 'Sales figures';
export const tableRange = { startRow: 2, startColumn: 2, endRow: 4, endColumn: 3 };
export const cells = value => [{ address: 'A1', value, formula: null, rawType: 'string', readOnly: false }];
export const view = (revision = 1, value = 'Original') => ({
    name: 'Planning', canWrite: true, canEdit: true, version: 'v' + revision,
    csrfToken: 'token-' + revision, mergeScope: 'same-sheet',
    sheets: [{ name: sheetName, readOnly: false, cells: cells(value), readOnlyRanges: [], layout: {
        tables: [{ range: tableRange, name: 'Sales', header: true, style: null, showRowStripes: true }],
        tableInputs: [{ ...tableRange, startRow: 3 }],
    } }, { name: 'Another sheet', readOnly: false, cells: [], readOnlyRanges: [] }],
});

export async function openWorkbook(t, initial, ...responses) {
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

export function warnsBeforeUnload({ window }) {
    const event = new window.Event('beforeunload', { cancelable: true });
    window.dispatchEvent(event);
    return event.defaultPrevented;
}

export function reviewStructure(workbook, container = workbook.dialog) {
    const action = recoveryAction(container);
    assert.ok(action, 'Review local edits is available');
    action.click();
    const recovery = workbook.element('editor-recovery');
    const result = recovery.querySelector('textarea').value;
    recovery.close();
    return result;
}

export function recoveryAction(container) {
    return container.querySelector('button[aria-controls="editor-recovery"]:not([hidden] *)');
}

export function scores() {
    const workbook = view();
    delete workbook.sheets[0].layout.tables;
    delete workbook.sheets[0].layout.tableInputs;
    workbook.sheets[0].cells = Object.entries({ A1: 'Name', B1: 'Score', A2: 'Ada', B2: '20', A3: 'Ben', B3: '10' })
        .map(([address, value]) => ({ ...cells(value)[0], address, rawType: address[0] === 'B' && address !== 'B1' ? 'number' : 'string' }));
    return workbook;
}

export function menuItem(workbook, label) {
    const item = [...workbook.document.querySelectorAll('[role="menu"] [role="menuitem"]')]
        .find(item => item.getAttribute('aria-label') === label);
    assert.ok(item, label);
    return item;
}

export function workbookCommands({ document, window }) {
    const detail = { items: [], suggested: [], origin: document.activeElement };
    document.dispatchEvent(new window.CustomEvent('editorcommands', { detail }));
    assert.equal(new Set(detail.items.map(item => item.id)).size, detail.items.length);
    return { ...detail, find: label => detail.items.find(item => item.label === label) };
}

export function headerView(revision = 1, title = 'Price') {
    const data = view(revision);
    data.sheets[0].layout.tables[0].editableHeaders = ['B2'];
    data.sheets[0].cells.push({ ...cells(title)[0], address: 'B2', readOnly: true },
        { ...cells('Rich text')[0], address: 'C2', readOnly: true });
    if (revision > 1) data.history = 'h' + revision;
    return data;
}
