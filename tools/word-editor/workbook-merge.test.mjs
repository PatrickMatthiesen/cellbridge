import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const readAsset = name => readFile(new URL(name, assets), 'utf8');
const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'workbook-client.js', 'workbook-summary.js', 'editor-session.js', 'workbook.js',
].map(readAsset));
const id = '19e24826-d120-4747-9e4b-c67676760c17';

function cell(address, value, options = {}) {
    return { address, value, formula: null, rawType: 'string', readOnly: false, calculated: false, ...options };
}

function sheet(name, cells, options = {}) {
    return { name, cells, readOnly: false, readOnlyRanges: [], ...options };
}

function view(number, sheets, options = {}) {
    return { name: 'Test workbook', version: 'v' + number, csrfToken: 'token-' + number,
        canWrite: true, canEdit: true, mergeScope: 'generation-and-sheets', sheets, ...options };
}

const conflict = () => Response.json({ error: 'The workbook changed.' }, { status: 409 });
const offline = () => { throw new Error('Connection lost'); };
const base = view(1, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'before')])]);
const fresh = view(2, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'peer')])]);
const saved = view(3, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'peer')])]);

function openWorkbook(t, initial, ...responses) {
    return openWorkbookWithResponder(t, initial, (_, index) => responses[index - 1]);
}

async function openWorkbookWithResponder(t, initial, respond) {
    t.mock.timers.enable({ apis: ['setTimeout', 'setInterval'] });
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id)
        .replaceAll('{{apiUrl}}', '/api/workbooks/' + id), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
    const { document } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    grid.style.cssText = '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    const requests = [];
    const presenceRequests = [];
    const readSignals = [];
    let peerVersion = initial.version;
    let online = true;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} };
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
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('save-status').textContent, 'Saved');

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
        edit(address, text, { draft = false } = {}) {
            this.select(address);
            value.focus();
            value.value = text;
            value.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType: 'insertText' }));
            if (!draft) value.blur();
        },
    };
}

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

const target = options => view(2, [sheet('Sheet1', [cell('A1', 'original', options)])]);
const range = { startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 };
const formulaCell = formula => cell('A1', '1', { formula, rawType: 'formula', calculated: true });
const numberText = [sheet('Sheet1', [cell('A1', '1')])];
for (const [reason, latest, initial = base] of [
    ['overlapping value', view(2, [sheet('Sheet1', [cell('A1', 'local')])])],
    ['overlapping formula', view(2, [sheet('Sheet1', [formulaCell('=2-1')])]),
        view(1, [sheet('Sheet1', [formulaCell('=1')])])],
    ['different raw type', view(2, [sheet('Sheet1', [cell('A1', '1', { rawType: 'number' })])]), view(1, numberText)],
    ['missing raw type', target({ rawType: undefined })],
    ['different scope', { ...fresh, mergeScope: 'replacement' }],
    ['missing fresh scope', { ...fresh, mergeScope: undefined }],
    ['no newer version', { ...fresh, version: base.version }],
    ['missing token', { ...fresh, csrfToken: '' }],
    ['read-only workbook', { ...fresh, canEdit: false }],
    ['read-only sheet', view(2, [sheet('Sheet1', base.sheets[0].cells, { readOnly: true })])],
    ['read-only cell', target({ readOnly: true })],
    ['read-only range at a blank target', view(2, [sheet('Sheet1', [], { readOnlyRanges: [range] })]), view(1, [sheet('Sheet1', [])])],
    ['renamed sheet', view(2, [sheet('Renamed', base.sheets[0].cells)])],
    ['reordered sheets', view(2, [sheet('Sheet2', []), ...base.sheets]), view(1, [...base.sheets, sheet('Sheet2', [])])],
    ['duplicate address', view(2, [sheet('Sheet1', [cell('A1', 'peer'), cell('A1', 'original')])])],
    ['unusable fresh view', view(2, [sheet('Sheet1', [], { readOnlyRanges: null })])],
    ['failed reread', offline],
]) {
    test('recovery stops on ' + reason, async t => {
        const editor = await openWorkbook(t, initial, conflict, latest);
        editor.edit('A1', 'local');
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
        assert.equal(editor.status(), 'Reload required');
        assert.equal(editor.value.value, 'local');
        assert.match(editor.notice(), /Copy your changes before reloading/);
        editor.autoSave();
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    });
}

test('a legacy view without scope makes no recovery read', async t => {
    const editor = await openWorkbook(t, { ...base, mergeScope: undefined }, conflict);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST']);
    assert.equal(editor.value.value, 'local');
});

test('a workbook without a presence scope does not send presence requests', async t => {
    const editor = await openWorkbook(t, base);
    await editor.advance(10000);
    assert.deepEqual(editor.presenceRequests, []);
    assert.deepEqual(editor.methods(), ['GET']);
});

for (const [reason, responses, methods, message] of [
    ['unknown first outcome', [offline], ['GET', 'POST'], /may have saved/],
    ['second conflict', [conflict, fresh, conflict], ['GET', 'POST', 'GET', 'POST'], /Copy your changes/],
    ['unknown retry outcome', [conflict, fresh, offline], ['GET', 'POST', 'GET', 'POST'], /may have saved/],
]) {
    test('the editor sends no more requests after ' + reason, async t => {
        const editor = await openWorkbook(t, base, ...responses);
        editor.edit('A1', 'local');
        editor.save();
        await setImmediate();
        assert.equal(editor.status(), 'Reload required');
        assert.equal(editor.value.value, 'local');
        assert.match(editor.notice(), message);
        editor.edit('A1', 'still local');
        editor.autoSave();
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), methods);
        assert.equal(editor.value.value, 'still local');
    });
}

test('an overlapping draft opened during the recovery read stays editable and blocks the retry', async t => {
    const get = Promise.withResolvers();
    const editor = await openWorkbook(t, base, conflict, () => get.promise);
    editor.edit('A1', 'local');
    editor.autoSave();
    await setImmediate();
    editor.edit('B1', 'unsaved draft', { draft: true });
    get.resolve(Response.json(fresh));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.equal(editor.status(), 'Reload required');
    assert.equal(editor.value.value, 'unsaved draft');
    assert.equal(editor.value.ownerDocument.activeElement, editor.value);
    assert.equal(editor.element('cell-A1').textContent, 'local');
});

test('a draft opened during the retry starts from the fresh cell and survives completion', async t => {
    const post = Promise.withResolvers();
    const final = view(4, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'new draft based on peer')])]);
    const editor = await openWorkbook(t, base, conflict, fresh, () => post.promise, final);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    editor.select('B1');
    assert.equal(editor.value.value, 'peer');
    editor.edit('B1', 'new draft based on peer', { draft: true });
    post.resolve(Response.json(saved));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.equal(editor.status(), 'Unsaved changes');
    assert.equal(editor.value.value, 'new draft based on peer');
    assert.equal(editor.value.ownerDocument.activeElement, editor.value);
    assert.equal(editor.element('cell-A1').textContent, 'local');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[4], {
        method: 'POST', token: 'token-3', body: { version: 'v3',
            changes: [{ sheet: 'Sheet1', address: 'B1', value: 'new draft based on peer' }] },
    });
    assert.equal(editor.status(), 'Saved');
});

test('the retry includes newer committed edits and omits edits undone during the reread', async t => {
    const get = Promise.withResolvers();
    const final = view(3, [sheet('Sheet1', [...fresh.sheets[0].cells, cell('C1', 'newer edit')])]);
    const editor = await openWorkbook(t, base, conflict, () => get.promise, final);
    editor.edit('A1', 'withdrawn edit');
    editor.save();
    await setImmediate();
    editor.element('undo').click();
    editor.edit('C1', 'newer edit');
    get.resolve(Response.json(fresh));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.deepEqual(editor.requests[3].body.changes, [{ sheet: 'Sheet1', address: 'C1', value: 'newer edit' }]);
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
});

test('a change committed during the reread blocks the retry if it overlaps a server edit', async t => {
    const get = Promise.withResolvers();
    const editor = await openWorkbook(t, base, conflict, () => get.promise);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    editor.edit('B1', 'newer edit');
    get.resolve(Response.json(fresh));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.equal(editor.status(), 'Reload required');
    assert.equal(editor.element('cell-A1').textContent, 'local');
    assert.equal(editor.element('cell-B1').textContent, 'newer edit');
});

test('an undo during the retry remains pending against the saved revision', async t => {
    const post = Promise.withResolvers();
    const restored = { ...fresh, version: 'v4' };
    const editor = await openWorkbook(t, base, conflict, fresh, () => post.promise, restored);
    editor.edit('A1', 'local');
    editor.autoSave();
    await setImmediate();
    editor.element('undo').click();
    post.resolve(Response.json(saved));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.equal(editor.status(), 'Unsaved changes');
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[4], {
        method: 'POST', token: 'token-3', body: { version: 'v3',
            changes: [{ sheet: 'Sheet1', address: 'A1', value: 'original' }] },
    });
    assert.equal(editor.status(), 'Saved');
});

test('undo history cannot restore stale values on a newly refreshed cell', async t => {
    const firstSave = view(2, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'previous local')])]);
    const peerSave = { ...fresh, version: 'v3' };
    const mergedSave = { ...saved, version: 'v4' };
    const editor = await openWorkbook(t, base, firstSave, conflict, peerSave, mergedSave);
    editor.edit('B1', 'previous local');
    editor.save();
    await setImmediate();
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    assert.equal(editor.element('undo').disabled, false);
    editor.element('undo').click();
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
});

test('redo history cannot restore a value over a newly refreshed cell', async t => {
    const editor = await openWorkbook(t, base, conflict, fresh, saved);
    editor.edit('A1', 'local');
    editor.edit('B1', 'undone local change');
    editor.element('undo').click();
    assert.equal(editor.element('redo').disabled, false);
    editor.save();
    await setImmediate();
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.element('redo').disabled, true);
    assert.equal(editor.element('cell-B1').textContent, 'peer');
});

const scoped = data => ({ ...data, presenceScope: 'workbook-generation' });

for (const delayRead of [false, true]) {
    test(`a reconnect hold stops automatic conflict recovery with a delayed ${delayRead ? 'fresh GET' : '409'}`, async t => {
        const delayed = Promise.withResolvers();
        const latest = scoped(fresh);
        const merged = scoped(view(3, [sheet('Sheet1', [...saved.sheets[0].cells, cell('C1', 'offline edit')])]));
        const editor = await openWorkbookWithResponder(t, scoped(base), (request, index) => {
            if (index === 1) return delayRead ? conflict : () => delayed.promise;
            if (request.method === 'GET') return delayRead && index === 2 ? () => delayed.promise : latest;
            return request.body.version === latest.version ? merged : conflict;
        });
        const syncStatus = editor.value.ownerDocument.querySelector('.editor-sync-status');
        const local = { sheet: 'Sheet1', address: 'A1', value: 'local' };
        const offlineEdit = { sheet: 'Sheet1', address: 'C1', value: 'offline edit' };
        const firstPost = { method: 'POST', token: 'token-1', body: { version: 'v1', changes: [local] } };
        const posts = () => editor.requests.filter(request => request.method === 'POST');

        editor.edit('A1', 'local');
        await editor.advance(1500);
        assert.deepEqual(editor.methods(), delayRead ? ['GET', 'POST', 'GET'] : ['GET', 'POST']);
        assert.deepEqual(posts(), [firstPost]);
        editor.connection(false);
        editor.edit('C1', 'offline edit');
        editor.reportPeerVersion(latest.version);
        editor.connection(true);
        await setImmediate();
        assert.match(syncStatus.textContent, /use save/i);

        delayed.resolve(delayRead ? Response.json(latest) : conflict());
        await setImmediate();
        await editor.advance(1500);
        assert.deepEqual(posts(), [firstPost]);
        assert.match(syncStatus.textContent, /use save/i);
        assert.equal(editor.element('cell-A1').textContent, 'local');
        assert.equal(editor.element('cell-B1').textContent, 'before');
        assert.equal(editor.element('cell-C1').textContent, 'offline edit');

        const saveButton = editor.element('save');
        assert.equal(saveButton.disabled, false);
        saveButton.click();
        await setImmediate();
        assert.deepEqual(posts(), [firstPost, {
            method: 'POST', token: 'token-1', body: { version: 'v1', changes: [local, offlineEdit] },
        }, {
            method: 'POST', token: 'token-2', body: { version: 'v2', changes: [local, offlineEdit] },
        }]);
        assert.equal(editor.status(), 'Saved');
        assert.doesNotMatch(syncStatus.textContent, /use save/i);
        assert.equal(editor.element('cell-A1').textContent, 'local');
        assert.equal(editor.element('cell-B1').textContent, 'peer');
        assert.equal(editor.element('cell-C1').textContent, 'offline edit');
    });
}

test('a second reconnect hold requires another explicit Save after a delayed successful retry', async t => {
    const delayed = Promise.withResolvers();
    const latest = scoped(fresh);
    const committed = scoped(saved);
    const peer = scoped(view(4, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'peer again')])]));
    const merged = scoped(view(5, [sheet('Sheet1', [...peer.sheets[0].cells, cell('C1', 'offline edit')])]));
    let server = scoped(base);
    const editor = await openWorkbookWithResponder(t, server, request => {
        if (request.method === 'GET') return server;
        if (request.body.version !== server.version) return conflict;
        if (server === latest) {
            server = committed;
            return () => delayed.promise;
        }
        assert.equal(server, peer);
        server = merged;
        return server;
    });
    const syncStatus = editor.value.ownerDocument.querySelector('.editor-sync-status');
    const saveButton = editor.element('save');
    const posts = () => editor.requests.filter(request => request.method === 'POST');
    const local = { sheet: 'Sheet1', address: 'A1', value: 'local' };
    const offlineEdit = { sheet: 'Sheet1', address: 'C1', value: 'offline edit' };
    const firstSavePosts = [
        { method: 'POST', token: 'token-1', body: { version: 'v1', changes: [local] } },
        { method: 'POST', token: 'token-2', body: { version: 'v2', changes: [local] } },
    ];

    editor.connection(false);
    editor.edit('A1', 'local');
    server = latest;
    editor.reportPeerVersion(server.version);
    editor.connection(true);
    await setImmediate();
    assert.match(syncStatus.textContent, /use save/i);
    assert.deepEqual(editor.methods(), ['GET']);

    saveButton.click();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.deepEqual(posts(), firstSavePosts);
    assert.equal(server, committed);

    editor.connection(false);
    editor.edit('C1', 'offline edit');
    server = peer;
    editor.reportPeerVersion(server.version);
    editor.connection(true);
    await setImmediate();
    assert.match(syncStatus.textContent, /use save/i);

    delayed.resolve(Response.json(committed));
    await setImmediate();
    assert.deepEqual(posts(), firstSavePosts, 'the first Save must not post the second offline edit');
    await editor.advance(1500);
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.match(syncStatus.textContent, /use save/i);
    assert.equal(editor.status(), 'Unsaved changes');
    assert.equal(editor.element('cell-C1').textContent, 'offline edit');

    saveButton.click();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST', 'POST', 'GET', 'POST']);
    assert.deepEqual(posts().slice(2), [
        { method: 'POST', token: 'token-3', body: { version: 'v3', changes: [offlineEdit] } },
        { method: 'POST', token: 'token-4', body: { version: 'v4', changes: [offlineEdit] } },
    ]);
    assert.equal(server, merged);
    assert.equal(editor.status(), 'Saved');
    assert.doesNotMatch(syncStatus.textContent, /use save/i);
    assert.equal(editor.element('cell-A1').textContent, 'local');
    assert.equal(editor.element('cell-B1').textContent, 'peer again');
    assert.equal(editor.element('cell-C1').textContent, 'offline edit');
});

test('the first heartbeat refreshes a workbook granted write access at the same version', async t => {
    const granted = scoped(base);
    const opened = { ...granted, canWrite: false, canEdit: false };
    const editor = await openWorkbook(t, opened, granted);

    assert.equal(editor.presenceRequests.length, 1);
    assert.deepEqual(editor.methods(), ['GET', 'GET']);
    assert.equal(editor.value.readOnly, false);
});

test('a clean peer refresh preserves the sheet, range, grid focus and scroll and clears history', async t => {
    const before = scoped(view(1, [...base.sheets, sheet('Sheet2', [cell('C9', 'before')])]));
    const localSave = scoped(view(2, [sheet('Sheet1', [cell('A1', 'local')]), before.sheets[1]]));
    const peerSave = scoped(view(3, [localSave.sheets[0], sheet('Sheet2', [cell('C9', 'peer')])]));
    const editor = await openWorkbook(t, before, localSave, peerSave);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    assert.equal(editor.element('undo').disabled, false);

    editor.switchSheet('Sheet2');
    editor.select('C9:D10');
    const grid = editor.element('grid');
    grid.scrollLeft = 126;
    grid.scrollTop = 112;
    editor.reportPeerVersion(peerSave.version);
    await editor.advance(5000);

    assert.deepEqual(editor.presenceRequests.at(-1), {
        path: '/api/workbooks/' + id + '/presence', method: 'POST', token: 'token-2',
    });
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.ok(editor.readSignals[1] instanceof grid.ownerDocument.defaultView.AbortSignal);
    assert.equal(editor.element('sheets').querySelector('[aria-pressed="true"]').textContent, 'Sheet2');
    assert.equal(editor.element('address').value, 'C9:D10');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-C9');
    assert.equal(editor.element('cell-D10').getAttribute('aria-selected'), 'true');
    assert.equal(grid.ownerDocument.activeElement, grid);
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], [126, 112]);
    assert.equal(editor.element('cell-C9').textContent, 'peer');
    assert.equal(editor.value.value, 'peer');
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('redo').disabled, true);
    assert.equal(editor.status(), 'Saved');
});

test('a peer refresh restores focus to a worksheet tab when sheets are reordered', async t => {
    const before = scoped(view(1, [...base.sheets, sheet('Sheet2', [])]));
    const peerSave = scoped(view(2, [before.sheets[1], before.sheets[0]]));
    const editor = await openWorkbook(t, before, peerSave);
    editor.switchSheet('Sheet2');
    const tabs = editor.element('sheets');
    tabs.lastElementChild.focus();
    editor.reportPeerVersion(peerSave.version);
    await editor.advance(5000);

    assert.equal(tabs.firstElementChild.textContent, 'Sheet2');
    assert.equal(tabs.firstElementChild.getAttribute('aria-pressed'), 'true');
    assert.equal(tabs.ownerDocument.activeElement, tabs.firstElementChild);
    assert.deepEqual(editor.methods(), ['GET', 'GET']);
});

test('a peer version change leaves committed local edits pending', async t => {
    const editor = await openWorkbook(t, scoped(base), scoped(fresh));
    await editor.advance(4999);
    const previousPolls = editor.presenceRequests.length;
    editor.edit('A1', 'local');
    editor.reportPeerVersion(fresh.version);
    await editor.advance(1);

    assert.equal(editor.presenceRequests.length, previousPolls + 1);
    assert.deepEqual(editor.methods(), ['GET']);
    assert.equal(editor.element('cell-A1').textContent, 'local');
    assert.equal(editor.element('cell-B1').textContent, 'before');
    assert.equal(editor.status(), 'Unsaved changes');
});

for (const draft of [null, 'open draft']) {
    test('a peer refresh leaves ' + (draft ? 'an in-flight value bar draft' : 'a newly opened value bar') + ' intact', async t => {
        const get = Promise.withResolvers();
        const editor = await openWorkbook(t, scoped(base), () => get.promise);
        editor.reportPeerVersion(fresh.version);
        await editor.advance(5000);
        assert.deepEqual(editor.methods(), ['GET', 'GET']);

        if (draft) editor.edit('B1', draft, { draft: true });
        else {
            editor.select('B1');
            editor.value.focus();
        }
        get.resolve(Response.json(scoped(fresh)));
        await setImmediate();

        assert.equal(editor.value.ownerDocument.activeElement, editor.value);
        assert.equal(editor.value.value, draft ?? 'before');
        assert.equal(editor.element('cell-B1').textContent, 'before');
        assert.equal(editor.status(), draft ? 'Unsaved changes' : 'Saved');
        assert.deepEqual(editor.methods(), ['GET', 'GET']);
    });
}
