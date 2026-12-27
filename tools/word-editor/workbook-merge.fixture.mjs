import assert from 'node:assert/strict';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'workbook-client.js', 'editor-session.js', 'workbook.js',
].map(readAsset));
export const id = '19e24826-d120-4747-9e4b-c67676760c17';

export function cell(address, value, options = {}) {
    return { address, value, formula: null, rawType: 'string', readOnly: false, calculated: false, ...options };
}

export function sheet(name, cells, options = {}) {
    return { name, cells, readOnly: false, readOnlyRanges: [], date1904: false, ...options };
}

export function view(number, sheets, options = {}) {
    return { name: 'Test workbook', version: 'v' + number, csrfToken: 'token-' + number,
        canWrite: true, canEdit: true, mergeScope: 'generation-and-sheets', sheets, ...options };
}

export const conflict = () => Response.json({ error: 'The workbook changed.' }, { status: 409 });
export const offline = () => { throw new Error('Connection lost'); };
export const unsupportedFill = { fill: 'unsupported', fillId: 3, fillFingerprint: 'a'.repeat(64) };
export const base = view(1, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'before')])]);
export const fresh = view(2, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'peer')])]);
export const saved = view(3, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'peer')])]);

export const internalLink = (address, targetSheet, targetAddress) => ({ address, targetSheet, targetAddress });

export function mouse(element, type, options = {}) {
    const { MouseEvent } = element.ownerDocument.defaultView;
    element.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, detail: 1, ...options }));
}

export function openWorkbook(t, initial, ...responses) {
    return openWorkbookWithResponder(t, initial, (_, index) => responses[index - 1]);
}

export async function openWorkbookWithResponder(t, initial, respond, { initialStatus = 'Saved', configureWindow } = {}) {
    t.mock.timers.enable({ apis: ['setTimeout', 'setInterval'] });
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id)
        .replaceAll('{{apiUrl}}', '/api/workbooks/' + id), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    closeAfterTest(t, window);
    const { document } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    const requests = [];
    const presenceRequests = [];
    const readSignals = [];
    let peerVersion = initial.version;
    let online = true;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} disconnect() {} };
    Object.assign(window, { setTimeout, clearTimeout, setInterval, clearInterval });
    window.fetch = async (url, { method, headers, body, signal }) => {
        const path = new URL(url, window.location.href).pathname;
        const token = new Headers(headers).get('X-CellBridge-CSRF');
        if (path.endsWith('/presence')) {
            presenceRequests.push({ path, method, token });
            return Response.json({ version: peerVersion, canWrite: true, collaborators: [{ name: 'Peer' }] });
        }
        const index = requests.length;
        const request = { method, token, body: body && JSON.parse(body) };
        requests.push(request);
        if (method === 'GET') readSignals.push(signal);
        const response = index === 0 ? initial : respond(request, index);
        return typeof response === 'function' ? response() : Response.json(response);
    };
    configureWindow?.(window);
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('save-status').textContent, initialStatus, element('notice-text').textContent);

    const value = element('value');
    return {
        element, requests, presenceRequests, readSignals, value,
        async advance(ms) {
            t.mock.timers.tick(ms);
            await setImmediate();
        },
        reportPeerVersion(version) { peerVersion = version; },
        connection(connected) {
            online = connected;
            window.dispatchEvent(new window.Event(online ? 'online' : 'offline'));
        },
        methods: () => requests.map(request => request.method),
        status: () => element('save-status').textContent,
        notice: () => element('notice-text').textContent,
        save: () => document.dispatchEvent(new window.KeyboardEvent('keydown', { key: 's', ctrlKey: true })),
        autoSave() {
            Object.defineProperty(document, 'visibilityState', { value: 'hidden', configurable: true });
            document.dispatchEvent(new window.Event('visibilitychange'));
        },
        select(address) {
            const name = element('address');
            name.focus();
            name.value = address;
            name.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter' }));
        },
        switchSheet(name) {
            [...element('sheets').children].find(button => button.textContent === name).click();
        },
        shortcut(key, modifiers = { ctrlKey: true }) {
            const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers });
            grid.dispatchEvent(event);
            return event.defaultPrevented;
        },
        choose(id, value) {
            const control = element(id);
            assert.equal(control.disabled, false);
            control.value = value;
            control.dispatchEvent(new window.Event('change', { bubbles: true }));
        },
        edit(address, text, { draft = false } = {}) {
            this.select(address);
            value.focus();
            value.value = text;
            value.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType: 'insertText' }));
            if (!draft) value.blur();
        },
    };
}

export const target = options => view(2, [sheet('Sheet1', [cell('A1', 'original', options)])]);
export const range = { startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 };
export const formulaCell = formula => cell('A1', '1', { formula, rawType: 'formula', calculated: true });

export function clipboardEvent(grid, type, data = new Map()) {
    const event = new grid.ownerDocument.defaultView.Event(type, { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: {
        types: [...data.keys()],
        getData: format => data.get(format) ?? '',
        setData: (format, value) => data.set(format, value),
    } });
    grid.dispatchEvent(event);
    assert.equal(event.defaultPrevented, true);
    return data;
}
