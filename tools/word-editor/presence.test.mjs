import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const script = await readAsset('editor-session.js');
const templates = Object.fromEntries(await Promise.all(['Word', 'Workbook', 'Slides'].map(async name =>
    [name, await readFile(new URL(name + '.html', assets), 'utf8')])));
const origin = 'https://cellbridge.test';
const api = '/workspace/api/document';
const model = {
    version: 'v1', presenceScope: 'scope', csrfToken: 'csrf', canEdit: true, text: 'Original',
};
const version = (version, fields) => ({ ...model, version, ...fields });
const heartbeat = (version = 'v1', canWrite = true, names = []) =>
    Response.json({ version, canWrite, collaborators: names.map(name => ({ name })) });

function openSession(t, {
    name = 'Word', initial = model, apiUrl = api, presence, socket, recovery,
    respond = () => heartbeat(), load = () => version('v2', { text: 'Peer edit' }),
    save = (_, attempt) => attempt.post(() => true),
} = {}) {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const markup = templates[name].replaceAll('{{apiUrl}}', apiUrl).replaceAll('{{libraryUrl}}', '/library');
    const { window } = new JSDOM(markup, { url: origin + '/editor', runScripts: 'outside-only', pretendToBeVisual: true });
    closeAfterTest(t, window);
    const { document } = window;
    window.setTimeout = setTimeout;
    window.clearTimeout = clearTimeout;
    if (socket) window.WebSocket = socket;
    let data = initial;
    let text = data.text;
    let busy = false;
    let hidden = false;
    let online = true;
    Object.defineProperty(document, 'visibilityState', { get: () => hidden ? 'hidden' : 'visible' });
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    const posts = [];
    const loads = [];
    const installs = [];
    const saves = [];
    window.fetch = async (url, options) => {
        const request = { url, ...options, body: JSON.parse(options.body) };
        posts.push(request);
        return respond(request, posts.length);
    };
    window.eval(script);
    const session = window.CellBridgeSession({
        recovery,
        dirty: () => text !== data.text,
        async save(automatic, attempt) {
            const draft = text;
            saves.push(draft);
            if (!await save(automatic, attempt)) return false;
            data = { ...data, text: draft };
            return true;
        },
    });
    const options = {
        presence,
        snapshot: () => data,
        busy: () => busy,
        load(signal) {
            loads.push(signal);
            return load(signal, loads.length);
        },
        install(fresh) {
            installs.push(fresh);
            data = fresh;
            text = fresh.text;
        },
    };
    session.collaborate(options);

    return {
        document, window, session, posts, loads, installs, saves,
        get text() { return text; },
        get message() { return document.querySelector('.editor-sync-status').textContent; },
        edit(value) {
            text = value;
            session.changed();
        },
        setBusy(value) { busy = value; },
        visibility(value) {
            hidden = value === 'hidden';
            document.dispatchEvent(new window.Event('visibilitychange'));
        },
        connection(connected) {
            online = connected;
            window.dispatchEvent(new window.Event(online ? 'online' : 'offline'));
        },
        async advance(ms) {
            t.mock.timers.tick(ms);
            await setImmediate();
        },
    };
}

function liveSession(t, { load, observe, respond } = {}) {
    const sockets = [], jumps = [];
    let head = 2;
    class Socket {
        static OPEN = 1;
        readyState = Socket.OPEN;
        sent = [];
        constructor(url) { this.url = url; sockets.push(this); }
        send(payload) { this.sent.push(JSON.parse(payload)); }
        close() { this.readyState = 3; this.onclose(); }
        pulse() { this.onmessage({ data: '{"heartbeat":true}' }); }
        receive(collaborators, version = 'v1', canWrite = true) {
            this.onmessage({ data: JSON.stringify({ collaborators, version, canWrite }) });
        }
    }
    const peer = { id: 'alice', name: 'Alice <Editor>', location: { anchor: 4, head: 5 } };
    const page = openSession(t, {
        socket: Socket, load,
        respond: respond ?? (request => request.body.renew ? new Response(null, { status: 204 })
            : Response.json({ version: 'v1', canWrite: true, collaborators: [], live: true })),
        presence: {
            observe,
            read: () => ({ anchor: head, head }),
            describe: location => 'Paragraph ' + location.head,
            markers: ({ head }) => [{ kind: 'caret', rect: { top: 30, bottom: 45, left: head } }],
            jump: location => { jumps.push(location.head); return location.head === 5 || 'Finish editing first.'; },
        },
    });
    const move = pos => {
        head = pos;
        page.document.dispatchEvent(new page.window.Event('selectionchange'));
    };
    return { page, sockets, jumps, move, peer };
}

test('live collaboration publishes only coordinates, combines rapid moves and jumps without writing', async t => {
    const { page, sockets, jumps, move, peer } = liveSession(t);
    await page.advance(0);
    const { presenceScope, tabId } = page.posts[0].body;
    assert.deepEqual(page.posts[0].body, { presenceScope, tabId, version: 'v1', location: { anchor: 2, head: 2 } });
    const [ws] = sockets;
    assert.equal(ws.url, 'wss://cellbridge.test' + api + '/presence/live');
    ws.onopen();
    ws.receive([]);
    move(3);
    await page.advance(100);
    assert.deepEqual(ws.sent, [{ presenceScope, tabId }]);
    ws.receive([peer]);
    assert.deepEqual(ws.sent[1], { version: 'v1', location: { anchor: 3, head: 3 } });
    move(8);
    move(9);
    await page.advance(100);
    assert.equal(ws.sent.length, 3);
    assert.deepEqual(ws.sent[2], { version: 'v1', location: { anchor: 9, head: 9 } });
    const details = page.document.querySelector('.editor-presence');
    const jump = details.querySelector('.editor-peer-jump');
    assert.equal(jump.title, 'Jump to Alice <Editor> at Paragraph 5');
    assertNoNode(details.querySelector('editor'));
    const marker = () => page.document.querySelector('.editor-peer-marker');
    assert.equal(marker().style.left, '5px');
    details.open = true;
    jump.click();
    assert.equal(details.open, false);
    ws.receive([{ ...peer, location: { anchor: 12, head: 12 } }]);
    assert.equal(marker().style.left, '12px');
    details.open = true;
    jump.click();
    assert.deepEqual(jumps, [5, 12]);
    assert.equal(details.open, true);
    assert.equal(details.querySelector('[role=status]').textContent, 'Finish editing first.');
    assert.deepEqual(page.saves, []);
    page.visibility('hidden');
    assert.equal(ws.readyState, 3);
    ws.receive([peer]);
    assertNoNode(marker());
    assert.equal(details.hidden, true);
});

test('a closed socket falls back to fresh coordinates on the next access check', async t => {
    const { page, sockets, move, peer } = liveSession(t);
    await page.advance(0);
    sockets[0].receive([peer]);
    sockets[0].close();
    move(10);
    await page.advance(5000);
    assert.deepEqual(page.posts[1].body.location, { anchor: 10, head: 10 });
    assertNoNode(page.document.querySelector('.editor-peer-layer'));
    assert.equal(page.message, '');
    page.edit('Save without the socket');
    assert.equal(await page.session.flush(), true);
    assert.deepEqual(page.saves, ['Save without the socket']);
});

test('a live update never draws another revision or replaces an unsaved draft', async t => {
    const { page, sockets, peer } = liveSession(t);
    await page.advance(0);
    sockets[0].receive([peer]);
    page.edit('Keep this');
    sockets[0].receive([peer], 'v2');
    assertNoNode(page.document.querySelector('.editor-peer-marker'));
    assert.equal(page.document.querySelector('.editor-peer-jump').disabled, true);
    assert.equal(page.document.querySelector('.editor-peer-address').textContent, 'Different saved version');
    await page.advance(0);
    assert.equal(page.text, 'Keep this');
    assert.deepEqual(page.loads, []);
    assert.deepEqual(page.saves, []);
});

test('live snapshots and quiet heartbeats drive clean refreshes and renew only the lease', async t => {
    const { page, sockets, peer } = liveSession(t);
    await page.advance(0);
    const [ws] = sockets;
    ws.receive([]);
    page.setBusy(true);
    ws.receive([peer], 'v2');
    assert.match(page.message, /update is pending/i);
    assert.deepEqual(page.loads, []);
    page.setBusy(false);
    page.session.setDraftDirty(true);
    ws.pulse();
    assert.deepEqual(page.loads, []);
    page.session.setDraftDirty(false);
    await page.advance(4000);
    ws.pulse();
    await page.advance(1000);
    assert.equal(page.text, 'Peer edit');
    assert.equal(page.installs.length, 1);
    assert.equal(page.posts.length, 1);
    await page.advance(3000);
    ws.pulse();
    await page.advance(2000);
    assert.equal(ws.readyState, 1);
    assert.deepEqual(page.posts[1].body, { presenceScope: 'scope', tabId: page.posts[0].body.tabId, renew: true });
    assert.equal(page.posts.length, 2);
    assert.equal(page.loads.length, 1);
});

test('a live write downgrade cancels a stale load and blocks draft saves immediately', async t => {
    const delayed = Promise.withResolvers();
    const { page, sockets } = liveSession(t, { load: () => delayed.promise });
    await page.advance(0);
    const [ws] = sockets;
    ws.receive([], 'v2');
    ws.pulse();
    assert.equal(page.loads.length, 1);
    page.edit('Keep this');
    ws.receive([], 'v2', false);
    assert.equal(page.loads[0].aborted, true);
    assert.match(page.session.saveBlock, /editing access changed/i);
    delayed.resolve(version('v2'));
    await page.advance(2000);
    assert.equal(page.text, 'Keep this');
    assert.equal(await page.session.flush(), false);
    assert.deepEqual(page.saves, []);
    assert.deepEqual(page.installs, []);
    assert.equal(page.posts.length, 1);
});

test('a stalled live socket falls back to one full HTTP check and ignores late frames', async t => {
    let observing = 0;
    const { page, sockets, peer, move } = liveSession(t, {
        observe() {
            observing++;
            return () => observing--;
        },
    });
    await page.advance(0);
    const [ws] = sockets;
    ws.receive([]);
    assert.equal(observing, 0);
    ws.receive([peer]);
    ws.receive([peer]);
    assert.equal(observing, 1);
    ws.receive([]);
    assert.equal(observing, 0);
    ws.receive([peer]);
    move(7);
    await page.advance(7999);
    assert.equal(page.posts.length, 1);
    await page.advance(1);
    assert.equal(ws.readyState, 3);
    assert.equal(observing, 0);
    assert.equal(page.posts.length, 2);
    assert.deepEqual(page.posts[1].body.location, { anchor: 7, head: 7 });
    ws.receive([peer], 'v3', false);
    assert.equal(page.session.saveBlock, '');
    assert.equal(observing, 0);
    await page.advance(5000);
    assert.equal(page.posts.length, 3);
    page.visibility('hidden');
    await page.advance(30000);
    assert.equal(page.posts.length, 4);
    assert.equal(page.posts.at(-1).body.leave, true);
});

test('a failed live lease check stops writes on lost sign-in and rejoins an expired tab', async t => {
    for (const status of [401, 409]) {
        await t.test(String(status), async subtest => {
            const { page, sockets } = liveSession(subtest, {
                respond: request => request.body.renew ? new Response(null, { status })
                    : Response.json({ version: 'v1', canWrite: true, collaborators: [], live: true }),
            });
            await page.advance(0);
            const [ws] = sockets;
            ws.receive([]);
            await page.advance(4000);
            ws.pulse();
            await page.advance(6000);
            await page.advance(0);
            assert.equal(ws.readyState, 3);
            if (status === 401) {
                await page.advance(60000);
                assert.match(page.session.saveBlock, /sign.in expired/i);
                assert.equal(page.posts.length, 2);
            } else {
                assert.equal(page.posts.length, 3);
                assert.deepEqual(page.posts[2].body, page.posts[0].body);
                assert.equal(page.session.saveBlock, '');
            }
        });
    }
});

test('a handshake timeout or unauthenticated frame restores HTTP checks', async t => {
    for (const scenario of ['timeout', 'early heartbeat', 'missing grant']) {
        await t.test(scenario, async subtest => {
            const { page, sockets } = liveSession(subtest);
            await page.advance(0);
            const [ws] = sockets;
            if (scenario === 'early heartbeat') ws.pulse();
            if (scenario === 'missing grant') ws.onmessage({ data: '{"version":"v2","collaborators":[]}' });
            await page.advance(scenario === 'timeout' ? 5000 : 0);
            assert.equal(ws.readyState, 3);
            assert.equal(page.posts.length, 2);
            assert.deepEqual(page.loads, []);
        });
    }
});

test('the recovery download retains its Blob until the browser has started reading it', async t => {
    const page = openSession(t, { recovery: () => ({ local: 'My draft' }) });
    const { window, document } = page;
    const revoked = [];
    let downloaded;
    window.URL.createObjectURL = blob => {
        assert.equal(blob.type, 'text/plain;charset=utf-8');
        assert.equal(blob.size, 8);
        return 'blob:local-edits';
    };
    window.URL.revokeObjectURL = url => revoked.push(url);
    window.HTMLAnchorElement.prototype.click = function () { downloaded = [this.href, this.download]; };
    document.querySelector('.editor-recovery').showModal = () => {};
    page.session.setRecoveryNeeded(true);
    document.querySelector('.editor-recovery-action button').click();
    document.querySelector('.editor-recovery [data-download]').click();
    assert.deepEqual(downloaded, ['blob:local-edits', 'cellbridge-local-edits.txt']);
    await page.advance(29999);
    assert.deepEqual(revoked, []);
    await page.advance(1);
    assert.deepEqual(revoked, ['blob:local-edits']);
});

test('absent scope and a cross-origin API each leave collaboration idle', async t => {
    for (const [name, options] of [
        ['missing scope', { initial: { ...model, presenceScope: undefined } }],
        ['cross-origin API', { apiUrl: 'https://another.test/api/document' }],
    ]) {
        await t.test(name, async subtest => {
            const page = openSession(subtest, options);
            await page.advance(15000);
            assert.deepEqual(page.posts, []);
            assert.deepEqual(page.loads, []);
            assert.equal(page.message, '');
            page.edit('Local edit');
            assert.equal(await page.session.flush(), true);
            assert.deepEqual(page.saves, ['Local edit']);
        });
    }
});

for (const [name, firstAction] of [['Word', '.review-tools'], ['Workbook', '#cell-note'], ['Slides', '#present']]) {
    test(name + ' discloses all collaborators and is quiet when alone', async t => {
        const names = ['Ada Lovelace', 'Grace Hopper', 'Katherine Johnson', '<jo>', 'Morgan'];
        const page = openSession(t, {
            name, respond: (_, count) => heartbeat('v1', true, count === 1 ? names : []),
        });
        const [request] = page.posts;
        const tabId = request.body.tabId;
        assert.match(tabId, /^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/i);
        assert.deepEqual(request.body, { presenceScope: 'scope', tabId });
        assert.equal(request.url, origin + api + '/presence');
        assert.equal(request.method, 'POST');
        assert.equal(request.mode, 'same-origin');
        assert.equal(request.credentials, 'same-origin');
        assert.equal(request.redirect, 'manual');
        assert.equal(request.headers['X-CellBridge-CSRF'], 'csrf');
        await setImmediate();

        const details = page.document.querySelector('.masthead > .editor-presence');
        assertSameNode(details.nextElementSibling, page.document.querySelector(firstAction));
        assert.equal(details.hidden, false);
        const summary = details.querySelector('summary');
        assert.match(summary.getAttribute('aria-label'), /Also here.*5/);
        assert.deepEqual([...summary.querySelectorAll('.editor-presence-avatars > span')].map(node => node.textContent),
            ['AL', 'GH', 'KJ', '+2']);
        summary.click();
        assert.equal(details.open, true);
        assert.equal(details.querySelector('h2').textContent, 'Also here');
        assert.deepEqual([...details.querySelectorAll('.editor-peer-name')].map(item => item.textContent), names);
        assert.equal(details.querySelector('.editor-peer-address').textContent, 'No position shared');
        assertNoNode(details.querySelector('jo'));
        summary.dispatchEvent(new page.window.KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
        assert.equal(details.open, false);
        assertSameNode(page.document.activeElement, summary);

        await page.advance(4999);
        assert.equal(page.posts.length, 1);
        await page.advance(1);
        assert.deepEqual(page.posts[1].body, request.body);
        assert.equal(details.hidden, true);
        assert.equal(details.querySelectorAll('li').length, 0);
        assertNoNode(page.document.querySelector('.editor-peer-layer'));
        assert.equal(page.message, '');
        assert.deepEqual(page.loads, []);
        assert.deepEqual(page.saves, []);
    });
}

test('installs only a clean version that matches the heartbeat', async t => {
    const page = openSession(t, {
        respond: () => heartbeat('v2'),
        load: (_, count) => count === 1 ? model : version('v2', { text: 'Peer edit', csrfToken: 'new-token' }),
    });
    const status = page.document.getElementById('save-status');
    const saveStatus = status.textContent;
    await setImmediate();
    assert.equal(page.text, 'Original');
    assert.match(page.message, /update is pending/i);
    assert.deepEqual(page.installs, []);
    await page.advance(5000);
    assert.equal(page.text, 'Peer edit');
    assert.equal(page.message, '');
    assert.equal(status.textContent, saveStatus);
    await page.advance(5000);
    assert.equal(page.posts[2].headers['X-CellBridge-CSRF'], 'new-token');
    assert.equal(page.loads.length, 2);
    assert.equal(page.installs.length, 1);
    assert.deepEqual(page.saves, []);
});

test('draft, composition, and editor-specific work defer loading a peer edit', async t => {
    const page = openSession(t, { respond: (_, count) => heartbeat(count === 1 ? 'v1' : 'v2') });
    await setImmediate();
    const composition = type => page.document.dispatchEvent(new page.window.Event(type));
    composition('compositionstart');
    page.edit('Local draft');
    await page.advance(5000);
    assert.equal(page.text, 'Local draft');
    assert.equal(page.loads.length, 0);
    assert.match(page.message, /update is pending/i);
    assert.deepEqual(page.saves, []);

    page.edit('Original');
    await page.advance(5000);
    assert.equal(page.loads.length, 0);
    composition('compositionend');
    page.setBusy(true);
    await page.advance(5000);
    assert.equal(page.loads.length, 0);
    page.setBusy(false);
    await page.advance(5000);
    assert.equal(page.text, 'Peer edit');
});

test('a local revision or new editor activity invalidates a read already in flight', async t => {
    const first = Promise.withResolvers();
    const second = Promise.withResolvers();
    const page = openSession(t, {
        respond: () => heartbeat('v2'), load: (_, count) => [first.promise, second.promise][count - 1],
    });
    const fresh = version('v2', { text: 'Peer edit' });
    await setImmediate();
    assert.equal(page.loads.length, 1);
    page.edit('Local draft');
    page.edit('Original');
    first.resolve(fresh);
    await setImmediate();
    assert.deepEqual(page.installs, []);

    await page.advance(5000);
    assert.equal(page.loads.length, 2);
    page.setBusy(true);
    second.resolve(fresh);
    await setImmediate();
    assert.equal(page.text, 'Original');
    assert.match(page.message, /update is pending/i);
    assert.deepEqual(page.installs, []);
    assert.deepEqual(page.saves, []);
});

test('a pending save and an uncertain save outcome each prevent refresh', async t => {
    const outcome = Promise.withResolvers();
    const page = openSession(t, {
        respond: (_, count) => heartbeat(count === 1 ? 'v1' : 'v2'),
        save: (_, attempt) => attempt.post(() => outcome.promise),
    });
    await setImmediate();
    page.edit('Submitted');
    const flushing = page.session.flush();
    await page.advance(5000);
    assert.equal(page.loads.length, 0);
    assert.equal(page.text, 'Submitted');
    outcome.reject(new TypeError('Connection lost after POST'));
    assert.equal(await flushing, false);
    assert.match(page.session.recoveryMessage, /may have saved your changes/i);
    assert.equal(page.session.saveBlock, '');

    page.edit('Original');
    await page.advance(5000);
    assert.equal(page.loads.length, 0);
    assert.match(page.message, /update is pending/i);
    assert.equal(await page.session.flush(), false);
    assert.deepEqual(page.saves, ['Submitted']);
});

test('write grant changes refresh the same version once and preserve a draft on downgrade', async t => {
    let allowed = true;
    const page = openSession(t, {
        respond: () => heartbeat('v1', allowed), load: () => ({ ...model, canEdit: allowed }),
    });
    await setImmediate();
    page.edit('Local draft');
    allowed = false;
    // Let presence report the downgrade while autosave is suspended.
    page.document.dispatchEvent(new page.window.Event('compositionstart'));
    await page.advance(5000);
    page.document.dispatchEvent(new page.window.Event('compositionend'));
    assert.equal(page.text, 'Local draft');
    assert.match(page.message, /editing access changed/i);
    assert.equal(await page.session.flush(), false);
    assert.deepEqual(page.saves, []);
    assert.deepEqual(page.loads, []);

    page.edit('Original');
    await page.advance(5000);
    assert.equal(page.installs[0].canEdit, false);
    assert.equal(page.message, '');
    await page.advance(5000);
    assert.equal(page.loads.length, 1);
    allowed = true;
    await page.advance(5000);
    assert.equal(page.installs[1].canEdit, true);
    await page.advance(5000);
    assert.equal(page.loads.length, 2);
});

test('an initial write denial refreshes a clean editor with write controls enabled', async t => {
    for (const [access, initial] of [
        ['editing', model], ['review only', { ...model, canEdit: false, canReview: true }],
    ]) {
        await t.test(access, async subtest => {
            const page = openSession(subtest, {
                initial,
                respond: () => heartbeat('v1', false),
                load: () => ({ ...model, canEdit: false, canReview: false }),
            });
            await setImmediate();
            assert.equal(page.installs[0].canEdit, false);
            assert.equal(page.installs[0].canReview, false);
            await page.advance(5000);
            assert.equal(page.loads.length, 1);
        });
    }
});

test('heartbeats refresh an upgraded grant until the view is writable', async t => {
    const readOnly = { ...model, canEdit: false, canWrite: false };
    const writable = { ...model, canWrite: true };
    const page = openSession(t, {
        initial: readOnly,
        load: (_, count) => count === 1 ? readOnly : writable,
    });
    await setImmediate();
    assert.equal(page.loads.length, 1);
    assert.deepEqual(page.installs, [readOnly]);
    await page.advance(5000);
    assert.deepEqual(page.installs, [readOnly, writable]);
    await page.advance(5000);
    assert.equal(page.loads.length, 2);
    assert.equal(page.message, '');
});

test('an offline draft waits for a successful heartbeat before autosave resumes', async t => {
    const rejoin = Promise.withResolvers();
    const page = openSession(t, {
        initial: { ...model, canWrite: true },
        respond: (_, count) => count === 1 ? heartbeat() : rejoin.promise,
    });
    const blocks = [];
    page.document.addEventListener('editorsaveavailabilitychange', () => blocks.push(page.session.saveBlock));
    await setImmediate();
    page.connection(false);
    assert.match(page.session.saveBlock, /offline/i);
    page.edit('Offline draft');
    await page.advance(15000);
    assert.equal(await page.session.flush(), false);
    assert.deepEqual(page.saves, []);
    assert.equal(page.posts.length, 1);

    page.connection(true);
    assert.match(page.session.saveBlock, /checking access/i);
    await page.advance(1500);
    assert.equal(page.posts.length, 2);
    assert.equal(await page.session.flush(), false);
    await assert.rejects(page.session.post(() => assert.fail('Unexpected POST')), /checking access/i);
    assert.deepEqual(page.saves, []);
    rejoin.resolve(heartbeat());
    await setImmediate();
    assert.equal(page.session.saveBlock, '');
    assert.equal(blocks.length, 3);
    assert.match(blocks[0], /offline/i);
    assert.match(blocks[1], /checking access/i);
    assert.equal(blocks[2], '');
    await page.advance(1500);
    assert.deepEqual(page.saves, ['Offline draft']);
    assert.equal(page.text, 'Offline draft');
    assert.equal(page.message, '');
});

test('reconnection preserves a draft when the heartbeat reports lost write access or a changed scope', async t => {
    for (const [condition, respond, message] of [
        ['write denied', () => heartbeat('v1', false), /editing access changed/i],
        ['scope changed', () => new Response(null, { status: 409 }), /changed on the server/i],
    ]) {
        await t.test(condition, async subtest => {
            const page = openSession(subtest, { respond: (_, count) => count === 1 ? heartbeat() : respond() });
            await setImmediate();
            page.connection(false);
            page.edit('Offline draft');
            page.connection(true);
            await setImmediate();
            await page.advance(1500);
            assert.match(page.message, message);
            assert.equal(page.text, 'Offline draft');
            assert.deepEqual(page.saves, []);
            assert.deepEqual(page.loads, []);
            assert.equal(await page.session.flush(), false);
            assert.equal(page.session.recoveryMessage, '');
        });
    }
});

test('a changed version on reconnect leaves the offline draft for manual save', async t => {
    const writes = [];
    const page = openSession(t, {
        initial: { ...model, canWrite: true },
        respond: (_, count) => heartbeat(count === 1 ? 'v1' : 'v2'),
        save: (automatic, attempt) => attempt.post(() => {
            writes.push(automatic);
            return true;
        }),
    });
    await setImmediate();
    page.connection(false);
    page.edit('Offline draft');
    page.connection(true);
    await setImmediate();
    page.visibility('hidden');
    await setImmediate();
    assert.deepEqual(writes, []);
    page.visibility('visible');
    await setImmediate();

    const presencePosts = page.posts.length;
    page.edit('Typed after reconnecting');
    await page.advance(1500);
    assert.deepEqual(writes, []);
    page.document.dispatchEvent(new page.window.Event('compositionstart'));
    page.edit('Edited offline draft');
    page.document.dispatchEvent(new page.window.Event('compositionend'));
    await page.advance(1500);
    await page.advance(2000);
    assert.equal(page.posts.length, presencePosts + 1);
    assert.match(page.message, /use save/i);
    assert.equal(page.session.saveBlock, '');
    assert.equal(page.document.querySelector('.editor-sync-status').hasAttribute('data-save-blocked'), false);
    assert.equal(await page.session.flush(), false);
    page.document.querySelector('.library-link').click();
    await setImmediate();
    assert.deepEqual(writes, []);
    assert.deepEqual(page.saves, []);
    assert.deepEqual(page.loads, []);

    const saving = page.session.flush({ explicit: true });
    assert.equal(await page.session.flush(), false);
    assert.equal(await saving, true);
    assert.deepEqual(writes, [false]);
    assert.deepEqual(page.saves, ['Edited offline draft']);
    assert.doesNotMatch(page.message, /use save/i);

    page.edit('New edit');
    await page.advance(1500);
    assert.deepEqual(writes, [false, true]);
    assert.deepEqual(page.saves, ['Edited offline draft', 'New edit']);
});

test('Back works after undoing a held draft and redo keeps the hold before the next heartbeat', async t => {
    const page = openSession(t, { respond: (_, count) => heartbeat(count === 1 ? 'v1' : 'v2') });
    const visited = [];
    page.window.navigation = {
        currentEntry: { index: 1 },
        entries: () => [{ url: origin + '/library', index: 0, key: 'library' }],
        traverseTo(key) {
            visited.push(key);
            return { committed: Promise.resolve() };
        },
    };
    const back = page.document.querySelector('.library-link');
    await setImmediate();
    page.connection(false);
    page.edit('Offline draft');
    page.connection(true);
    await setImmediate();
    assert.match(page.message, /use save/i);

    page.edit('Original');
    back.click();
    await setImmediate();
    assert.deepEqual(visited, ['library']);
    assert.equal(page.posts.length, 2);
    assert.deepEqual(page.saves, []);
    assert.match(page.message, /use save/i);

    page.edit('Offline draft');
    await page.advance(1500);
    back.click();
    await setImmediate();
    assert.deepEqual(visited, ['library']);
    assert.equal(page.posts.length, 2);
    assert.equal(await page.session.flush(), false);
    assert.deepEqual(page.saves, []);
    assert.deepEqual(page.loads, []);
    assert.match(page.message, /use save/i);
});

test('installing the peer version into a clean editor restores autosave', async t => {
    const fresh = version('v2', { text: 'Peer edit' });
    const page = openSession(t, {
        respond: (_, count) => heartbeat(count === 1 ? 'v1' : 'v2'),
        load: (_, count) => count === 1 ? model : fresh,
    });
    await setImmediate();
    page.connection(false);
    page.edit('Offline draft');
    page.connection(true);
    await setImmediate();

    page.edit('Original');
    await page.advance(5000);
    assert.equal(page.loads.length, 1);
    assert.deepEqual(page.installs, []);
    assert.equal(await page.session.flush(), false);

    await page.advance(5000);
    assert.deepEqual(page.installs, [fresh]);
    assert.equal(page.text, 'Peer edit');
    assert.equal(page.message, '');
    page.edit('New edit');
    await page.advance(1500);
    assert.deepEqual(page.saves, ['New edit']);
});

test('a rejected explicit save keeps the hold when the editor became clean during the save', async t => {
    const outcome = Promise.withResolvers();
    let attempts = 0;
    const page = openSession(t, {
        respond: (_, count) => heartbeat(count === 1 ? 'v1' : 'v2'),
        save: (_, attempt) => attempt.post(() => ++attempts === 1 ? outcome.promise : true),
    });
    await setImmediate();
    page.connection(false);
    page.edit('Offline draft');
    page.connection(true);
    await setImmediate();

    const saving = page.session.flush({ explicit: true });
    await setImmediate();
    assert.equal(attempts, 1);
    page.edit('Original');
    outcome.reject(Object.assign(new Error('Locked'), { status: 423 }));
    assert.equal(await saving, false);
    assert.equal(page.session.recoveryMessage, '');

    page.edit('Offline draft');
    await page.advance(1500);
    assert.equal(await page.session.flush(), false);
    assert.equal(attempts, 1);
    assert.match(page.message, /use save/i);
    assert.equal(await page.session.flush({ explicit: true }), true);
    assert.equal(attempts, 2);
    assert.doesNotMatch(page.message, /use save/i);
});

test('a standalone review POST cannot use the permission of an explicit save for a held draft', async t => {
    const proceed = Promise.withResolvers();
    const writes = [];
    let activeAttempt;
    const page = openSession(t, {
        respond: (_, count) => heartbeat(count === 1 ? 'v1' : 'v2'),
        async save(_, attempt) {
            activeAttempt = attempt;
            await proceed.promise;
            return attempt.post(() => {
                writes.push('Draft');
                return true;
            });
        },
    });
    await setImmediate();
    page.connection(false);
    page.edit('Offline draft');
    page.connection(true);
    await setImmediate();
    assert.match(page.message, /use save/i);

    const saving = page.session.flush({ explicit: true });
    await setImmediate();
    activeAttempt.checkSavePermission();
    await assert.rejects(page.session.post(() => writes.push('Review')), error =>
        page.session.isSaveUnavailable(error) && /use save/i.test(error.message));
    assert.deepEqual(writes, []);
    assert.equal(page.session.recoveryMessage, '');

    proceed.resolve();
    assert.equal(await saving, true);
    assert.deepEqual(writes, ['Draft']);
    await page.session.post(() => writes.push('Review'));
    assert.deepEqual(writes, ['Draft', 'Review']);
});

test('a second divergent reconnect requires a new explicit save before a retry can write', async t => {
    const retry = Promise.withResolvers();
    const writes = [];
    let serverVersion = 'v1';
    let firstAttempt;
    let retryPost;
    const page = openSession(t, {
        respond: () => heartbeat(serverVersion),
        async save(_, attempt) {
            if (writes.length) {
                return attempt.post(() => {
                    writes.push('Second save');
                    return true;
                });
            }
            firstAttempt = attempt;
            await assert.rejects(attempt.post(() => {
                writes.push('First explicit save');
                throw Object.assign(new Error('Version conflict'), { status: 409 });
            }), { status: 409 });
            await retry.promise;
            retryPost = attempt.post(() => {
                writes.push('Delayed retry');
                return true;
            });
            return retryPost;
        },
    });
    await setImmediate();
    page.connection(false);
    page.edit('First offline draft');
    serverVersion = 'v2';
    page.connection(true);
    await setImmediate();
    assert.match(page.message, /use save/i);

    const saving = page.session.flush({ explicit: true });
    await setImmediate();
    assert.deepEqual(writes, ['First explicit save']);
    page.connection(false);
    page.edit('Second offline draft');
    serverVersion = 'v3';
    page.connection(true);
    await setImmediate();
    assert.equal(page.posts.length, 3);
    assert.match(page.message, /use save/i);

    const requiresManualSave = error =>
        page.session.isSaveUnavailable(error) && /use save/i.test(error.message);
    assert.throws(() => firstAttempt.checkSavePermission(), requiresManualSave);
    retry.resolve();
    const result = await saving;
    assert.deepEqual(writes, ['First explicit save']);
    await assert.rejects(retryPost, requiresManualSave);
    assert.equal(result, false);
    assert.equal(page.session.recoveryMessage, '');
    assert.equal(page.text, 'Second offline draft');
    assert.equal(await page.session.flush(), false);
    assert.deepEqual(page.saves, ['First offline draft']);

    assert.equal(await page.session.flush({ explicit: true }), true);
    assert.deepEqual(writes, ['First explicit save', 'Second save']);
    assert.deepEqual(page.saves, ['First offline draft', 'Second offline draft']);
    assert.doesNotMatch(page.message, /use save/i);
});

test('a second divergent reconnect keeps the hold after a successful explicit save response', async t => {
    const firstResponse = Promise.withResolvers();
    let serverVersion = 'v1';
    let writes = 0;
    const page = openSession(t, {
        respond: () => heartbeat(serverVersion),
        save: (_, attempt) => attempt.post(() => ++writes === 1 ? firstResponse.promise : true),
    });
    await setImmediate();
    page.connection(false);
    page.edit('First offline draft');
    serverVersion = 'v2';
    page.connection(true);
    await setImmediate();
    assert.match(page.message, /use save/i);

    const saving = page.session.flush({ explicit: true });
    await setImmediate();
    assert.equal(writes, 1);
    page.connection(false);
    page.edit('Second offline draft');
    serverVersion = 'v3';
    page.connection(true);
    await setImmediate();
    assert.equal(page.posts.length, 3);

    firstResponse.resolve(true);
    assert.equal(await saving, false);
    await page.advance(1500);
    assert.equal(await page.session.flush(), false);
    assert.equal(writes, 1);
    assert.deepEqual(page.saves, ['First offline draft']);
    assert.equal(page.text, 'Second offline draft');
    assert.match(page.message, /use save/i);
    assert.equal(page.session.recoveryMessage, '');

    assert.equal(await page.session.flush({ explicit: true }), true);
    assert.equal(writes, 2);
    assert.deepEqual(page.saves, ['First offline draft', 'Second offline draft']);
    assert.doesNotMatch(page.message, /use save/i);
});

test('an uncertain manual save of a divergent offline draft blocks further writes', async t => {
    const page = openSession(t, {
        respond: (_, count) => heartbeat(count === 1 ? 'v1' : 'v2'),
        save: (_, attempt) => attempt.post(() => { throw new TypeError('Connection lost after POST'); }),
    });
    await setImmediate();
    page.connection(false);
    page.edit('Offline draft');
    page.connection(true);
    await setImmediate();

    assert.equal(await page.session.flush({ explicit: true }), false);
    assert.match(page.message, /may have saved your changes/i);
    page.edit('Original');
    page.edit('New edit');
    await page.advance(5000);
    page.visibility('hidden');
    assert.equal(await page.session.flush({ explicit: true }), false);
    assert.match(page.session.recoveryMessage, /may have saved your changes/i);
    assert.deepEqual(page.saves, ['Offline draft']);
    assert.deepEqual(page.loads, []);
});

test('restoring write access lets a user save their draft without automatically replaying it', async t => {
    let allowed = true;
    const text = 'Saved by the user';
    const page = openSession(t, {
        initial: { ...model, canWrite: true },
        respond: () => heartbeat('v1', allowed),
    });
    const blocks = [];
    page.document.addEventListener('editorsaveavailabilitychange', () => blocks.push(page.session.saveBlock));
    await setImmediate();
    page.document.dispatchEvent(new page.window.Event('compositionstart'));
    page.edit(text);
    allowed = false;
    await page.advance(5000);
    page.document.dispatchEvent(new page.window.Event('compositionend'));
    assert.match(page.message, /editing access changed/i);
    assert.match(page.session.saveBlock, /editing access changed/i);
    const warning = page.document.querySelector('.editor-sync-status').firstChild;
    await page.advance(5000);
    assertSameNode(page.document.querySelector('.editor-sync-status').firstChild, warning);
    assert.deepEqual(blocks, [page.session.saveBlock]);
    assert.equal(await page.session.flush(), false);

    page.connection(false);
    allowed = true;
    page.connection(true);
    await setImmediate();
    await page.advance(1500);
    assert.equal(page.message, '');
    assert.equal(page.session.saveBlock, '');
    assert.deepEqual(page.saves, []);
    assert.deepEqual(page.loads, []);
    assert.equal(await page.session.flush(), true);
    assert.deepEqual(page.saves, [text]);
    assert.equal(page.text, text);
});

test('lost access, generation changes and sign-in stop presence and block writes', async t => {
    for (const [condition, respond, load, message] of [
        ['access denied', () => new Response(null, { status: 403 }), undefined, /request access/i],
        ['document missing', () => new Response(null, { status: 404 }), undefined, /reopening/i],
        ['invalid request token', () => new Response(null, { status: 400 }), undefined, /reopen/i],
        ['stale generation', () => new Response(null, { status: 409 }), undefined, /reopen/i],
        ['initial read redirects', () => Response.redirect(origin + '/sign-in', 302), undefined, /sign in/i],
        ['opaque redirect', () => ({ type: 'opaqueredirect', status: 0, ok: false }), undefined, /sign in/i],
        ['scope changes in the refresh', () => heartbeat('v2'),
            () => version('v2', { presenceScope: 'other-scope' }), /reopen/i],
        ['access changes during the refresh', () => heartbeat('v2'),
            () => { throw Object.assign(new Error('Forbidden'), { status: 403 }); }, /request access/i],
    ]) {
        await t.test(condition, async subtest => {
            const page = openSession(subtest, { respond, load });
            const blocks = [];
            page.document.addEventListener('editorsaveavailabilitychange', () => blocks.push(page.session.saveBlock));
            await setImmediate();
            assert.match(page.message, message);
            assert.match(page.message, /^Saving is blocked\./);
            assert.match(page.session.saveBlock, message);
            if (condition === 'stale generation') assert.match(page.message, /editing session changed on the server/i);
            assert.deepEqual(page.installs, []);
            page.edit('Preserved draft');
            assert.equal(await page.session.flush({ explicit: true }), false);
            page.connection(false);
            page.connection(true);
            assert.deepEqual(blocks, [page.session.saveBlock]);
            await page.advance(15000);
            assert.equal(page.text, 'Preserved draft');
            assert.equal(page.posts.length, 1);
            assert.equal(await page.session.flush(), false);
            await assert.rejects(page.session.post(() => assert.fail('Terminal state allowed a write')), message);
            assert.deepEqual(page.saves, []);
            assert.equal(page.session.recoveryMessage, '');
        });
    }
});

test('timeouts back off without overlapping requests and reconnect immediately when online', async t => {
    const page = openSession(t, {
        respond: ({ signal }, count) => {
            if (count === 2) throw new TypeError('Network failure');
            if (count > 2) return heartbeat();
            return new Promise((_, reject) => signal.addEventListener('abort', () => reject(signal.reason)));
        },
    });
    await page.advance(5000);
    assert.equal(page.posts.length, 1);
    assert.equal(page.posts[0].signal.aborted, false);
    await page.advance(5000);
    assert.equal(page.posts[0].signal.aborted, true);
    assert.match(page.message, /reconnecting/i);
    await page.advance(9999);
    assert.equal(page.posts.length, 1);
    await page.advance(1);
    assert.equal(page.posts.length, 2);
    await page.advance(19999);
    assert.equal(page.posts.length, 2);

    page.connection(false);
    assert.match(page.message, /offline/i);
    await page.advance(60000);
    assert.equal(page.posts.length, 2);
    page.connection(true);
    await setImmediate();
    assert.equal(page.posts.length, 3);
    assert.equal(page.message, '');
    await page.advance(5000);
    assert.equal(page.posts.length, 4);
});

test('hiding and pagehide leave once, and pageshow resumes with the same tab ID', async t => {
    const departure = Promise.withResolvers();
    const page = openSession(t, {
        respond: request => request.body.leave ? departure.promise : heartbeat('v2'),
        load: signal => new Promise((_, reject) => signal.addEventListener('abort', () => reject(signal.reason))),
    });
    await setImmediate();
    assert.equal(page.loads.length, 1);
    const { tabId } = page.posts[0].body;
    page.visibility('hidden');
    page.window.dispatchEvent(new page.window.PageTransitionEvent('pagehide'));
    assert.equal(page.loads[0].aborted, true);
    assert.equal(page.posts.length, 2);
    assert.deepEqual(page.posts[1].body, { presenceScope: 'scope', tabId, leave: true });
    assert.equal(page.posts[1].keepalive, true);
    assert.equal(page.posts[1].headers['X-CellBridge-CSRF'], 'csrf');
    page.visibility('visible');
    page.window.dispatchEvent(new page.window.PageTransitionEvent('pageshow', { persisted: true }));
    await setImmediate();
    assert.equal(page.posts.length, 2);
    departure.resolve(new Response(null, { status: 204 }));
    await setImmediate();
    assert.equal(page.posts.length, 3);
    assert.deepEqual(page.posts[2].body, { presenceScope: 'scope', tabId });
    assert.deepEqual(page.installs, []);
    page.connection(false);
    await setImmediate();
});

test('a sign-in challenge during leave blocks writes after the page returns', async t => {
    const page = openSession(t, {
        respond: request => request.body.leave ? new Response(null, { status: 401 }) : heartbeat(),
    });
    await setImmediate();
    page.visibility('hidden');
    await setImmediate();
    page.visibility('visible');
    page.edit('Keep this draft');
    await page.advance(5000);
    assert.match(page.message, /sign in/i);
    assert.equal(page.posts.length, 2);
    assert.equal(page.text, 'Keep this draft');
    assert.equal(await page.session.flush(), false);
    assert.deepEqual(page.saves, []);
});
