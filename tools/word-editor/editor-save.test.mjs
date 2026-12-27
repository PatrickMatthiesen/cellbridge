import assert from 'node:assert/strict';
import { webcrypto } from 'node:crypto';
import { test } from 'node:test';
import { setImmediate, setTimeout as delay } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { draftIndex } from './editor-draft-index.fixture.mjs';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const id = '19e24826-d120-4747-9e4b-c67676760c17';
const origin = 'https://cellbridge.test';
const library = origin + '/library';
const revision = { name: 'Test file', version: 'v1', csrfToken: 'token-1', canEdit: true, canWrite: true };
const word = {
    ...revision,
    paragraphs: [{
        source: 0, style: 'normal', align: 'left', readOnly: false,
        runs: [{ text: 'original', sourceRun: 0 }],
    }],
};
const workbook = {
    ...revision,
    canWrite: true,
    sheets: [{
        name: 'Sheet1',
        cells: [{ address: 'A1', value: 'original', formula: null, rawType: 'string', readOnly: false }],
        readOnly: false,
        readOnlyRanges: [],
    }],
};
const slides = {
    ...revision,
    deck: {
        width: 100, height: 100, readOnly: false,
        slides: [{ shapes: [{
            id: 1, x: 0, y: 0, width: 50, height: 50, fontSize: 10,
            paragraphs: [{ text: 'original', readOnly: false }],
        }] }],
    },
};

async function openEditor(t, name, data, post, { fakeTimers = false, draft } = {}) {
    const markup = (await readAsset(name + '.html'))
        .replaceAll('{{documentId}}', id)
        .replaceAll('{{apiUrl}}', '/api/editor')
        .replaceAll('{{libraryUrl}}', '/library');
    const { window } = new JSDOM(markup, { url: origin + '/edit/' + id, runScripts: 'outside-only' });
    closeAfterTest(t, window);
    const { document } = window;
    window.HTMLDialogElement.prototype.showModal = function () { this.open = true; };
    window.HTMLDialogElement.prototype.close = function () {
        this.open = false;
        this.dispatchEvent(new window.Event('close'));
    };
    let online = true;
    let current = data;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    if (fakeTimers) {
        t.mock.timers.enable({ apis: ['setTimeout'] });
        window.setTimeout = setTimeout;
        window.clearTimeout = clearTimeout;
    }
    const requests = [];
    const visited = [];
    window.navigation = {
        currentEntry: { index: 1 },
        entries: () => [{ url: library, index: 0, key: 'library' }],
        traverseTo(key) {
            visited.push(key);
            return { committed: Promise.resolve() };
        },
    };
    window.TextEncoder = TextEncoder;
    if (draft) {
        Object.defineProperty(window, 'crypto', { value: webcrypto });
        window.TextDecoder = TextDecoder;
        window.indexedDB = draft.index;
        window.WebSocket = undefined;
    }
    window.ResizeObserver = class { observe() {} disconnect() {} };
    if (name === 'Word') {
        window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
        window.Range.prototype.getBoundingClientRect = () => new window.DOMRect();
        window.Range.prototype.getClientRects = () => [];
    }
    window.fetch = async (url, options) => {
        const path = new URL(url, window.location.href).pathname;
        if (path === '/api/editor/draft-key') return draft.keyRequest(JSON.parse(options.body), current.version);
        if (path === '/api/editor/presence') {
            return Response.json({ version: current.version, canWrite: current.canWrite, collaborators: [] });
        }
        if (options.method !== 'POST') return Response.json(current);
        requests.push(options);
        return post(requests.length, JSON.parse(options.body));
    };
    const scripts = name === 'Workbook'
        ? ['workbook-client.js', 'editor-session.js', 'workbook.js']
        : name === 'Slides' ? ['editor-session.js', 'slides.js'] : ['editor-session.js', 'word.js'];
    if (name === 'Workbook') {
        document.documentElement.style.cssText =
            '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    }
    for (const script of scripts) window.eval(await readAsset(script));
    await setImmediate();
    const status = document.getElementById('save-status');
    assert.equal(status.textContent, 'Saved');
    const fields = { Word: '#editor [role="textbox"]', Workbook: '#value', Slides: '#canvas textarea' };
    const field = document.querySelector(fields[name]);
    const notice = document.getElementById(name === 'Slides' ? 'message' : 'notice-text');
    return {
        document, window, notice, status, requests, visited,
        get text() { return name === 'Word' ? field.textContent : field.value; },
        save: document.getElementById('save'),
        retry: document.getElementById('retry'),
        back: document.querySelector('.library-link'),
        connection(connected, latest = current) {
            online = connected;
            current = latest;
            window.dispatchEvent(new window.Event(online ? 'online' : 'offline'));
        },
        async advance(ms) {
            t.mock.timers.tick(ms);
            await setImmediate();
        },
        async edit(text) {
            field.focus();
            if (name === 'Word') {
                const node = document.createTreeWalker(field, window.NodeFilter.SHOW_TEXT).nextNode();
                // Simulate the contenteditable mutation that jsdom leaves to the browser.
                node.replaceData(0, node.length, text);
                document.getSelection().collapse(node, text.length);
                field.dispatchEvent(new window.InputEvent('input', { bubbles: true }));
                await setImmediate();
                return;
            }
            field.value = text;
            field.dispatchEvent(new window.Event('input', { bubbles: true }));
            field.blur();
        },
        saveShortcut() {
            document.dispatchEvent(new window.KeyboardEvent('keydown', {
                key: 's', ctrlKey: true, cancelable: true,
            }));
        },
        hide() {
            Object.defineProperty(document, 'visibilityState', { value: 'hidden' });
            document.dispatchEvent(new window.Event('visibilitychange'));
        },
    };
}

const draftProjection = [
    ['Word', word, (data, value) => ({ ...data, paragraphs: [{ ...data.paragraphs[0], runs: [{ text: value, sourceRun: 0 }] }] }),
        request => request.paragraphs[0].runs.map(run => run.text).join('')],
    ['Workbook', workbook, (data, value) => ({ ...data, sheets: [{ ...data.sheets[0], cells: [{ ...data.sheets[0].cells[0], value }] }] }),
        request => request.changes[0].value],
    ['Slides', slides, (data, text) => {
        const deck = structuredClone(data.deck);
        deck.slides[0].shapes[0].paragraphs[0].text = text;
        return { ...data, deck };
    }, request => request.changes[0].text],
];

function draftFixture() {
    const { index, records } = draftIndex();
    const envelopes = new Map();
    let authorized = true;
    const expiresAt = Date.now() + 60 * 60 * 1000;
    return {
        index, records,
        view: view => ({ ...view, presenceScope: 'file', draftScope: 'a'.repeat(43) }),
        authorize: value => { authorized = value; },
        keyRequest({ scope, envelope }, version) {
            if (!authorized) return Response.json({}, { status: 403 });
            if (envelope) {
                const issued = envelopes.get(envelope);
                return issued?.scope === scope ? Response.json({ key: issued.key, version, expiresAt })
                    : Response.json({}, { status: 410 });
            }
            const key = Buffer.from(webcrypto.getRandomValues(new Uint8Array(32))).toString('base64url');
            const token = webcrypto.randomUUID();
            envelopes.set(token, { key, scope });
            return Response.json({ key, version, expiresAt, envelope: token });
        },
    };
}

async function eventually(predicate, description) {
    for (let attempt = 0; attempt < 200; attempt++) {
        if (predicate()) return;
        await delay(10);
    }
    assert.fail(description);
}

function showDrafts(editor) {
    editor.document.querySelector('.editor-draft-button').click();
    const dialog = editor.document.getElementById('editor-stored-drafts');
    return selector => dialog.querySelector(selector);
}

for (const [name, data, update, valueSent] of draftProjection) {
    test(`${name} explicitly recovers an encrypted draft through the normal save route`, async t => {
        const draft = draftFixture();
        const original = draft.view(data);
        const edited = '<private text>';
        const editor = await openEditor(t, name, original, () => assert.fail('Unexpected save'), { draft });
        editor.connection(false);
        await editor.edit('Changes before opting in');
        await delay(175);
        assert.equal(draft.records.size, 0);
        editor.connection(true);
        const local = showDrafts(editor);
        local('[data-opt-in]').click();
        await eventually(() => draft.records.size === 1, 'Expected first encrypted checkpoint');
        local('form').closest('dialog').close();
        editor.connection(false);
        await editor.edit(edited);
        const [{ stamp }] = draft.records.values();
        await eventually(() => [...draft.records.values()][0].stamp !== stamp, 'Expected encrypted checkpoint update');
        const [record] = draft.records.values();
        assert.ok(record.ciphertext.byteLength > 16);
        assert.ok(!Buffer.from(record.ciphertext).includes(edited));
        assert.ok(!JSON.stringify(record).includes(original.csrfToken));
        assert.equal(editor.window.localStorage.length, 0);
        editor.window.close();

        const reopened = await openEditor(t, name, original, (_, request) => {
            assert.equal(request.version, original.version);
            assert.equal(valueSent(request), edited);
            return Response.json({ ...update(original, edited), version: 'v2' });
        }, { draft });
        const review = showDrafts(reopened);
        await eventually(() => review('select').options.length === 1, 'Expected the reopened file to list the saved draft');
        assert.equal(review('[data-opt-in]').checked, false);
        review('[data-review]').click();
        await eventually(() => review('textarea').value.includes(edited), 'Expected review to display the edited text');
        assert.equal(reopened.requests.length, 0);
        assert.equal(review('[data-restore]').disabled, false, review('[data-review-status]').textContent);
        review('[data-restore]').click();
        await eventually(() => draft.records.size === 0, 'Expected confirmation to remove the draft');
        assert.equal(reopened.requests.length, 1);
        assert.match(review('[data-review-status]').textContent, /Draft recovered and saved/);
    });
}

test('Draft recovery isolates tabs and accounts, keeps an earlier checkpoint on quota failure and allows stale export or discard', async t => {
    const draft = draftFixture();
    const original = draft.view(workbook);
    async function write(label) {
        const editor = await openEditor(t, 'Workbook', original, () => assert.fail('Unexpected save'), { draft });
        const dialog = showDrafts(editor);
        dialog('[data-opt-in]').click();
        await eventually(() => dialog('[data-storage-status]').textContent.includes(' is on '), 'Expected storage to be on');
        dialog('form').closest('dialog').close();
        editor.connection(false);
        await editor.edit(label);
        await eventually(() => dialog('[data-storage-status]').textContent.includes('saved in this browser'), 'Expected checkpoint');
        return editor;
    }
    const first = await write('First tab');
    const second = await write('Second tab');
    assert.equal(draft.records.size, 2);
    const stamps = [...draft.records.values()].map(({ stamp }) => stamp);
    draft.index.failWrite = true;
    await second.edit('Unstored change');
    await eventually(() => second.document.querySelector('.editor-draft-button').textContent.includes('needs attention'), 'Expected storage error');
    assert.deepEqual([...draft.records.values()].map(({ stamp }) => stamp), stamps);
    first.window.close();
    second.window.close();

    const other = await openEditor(t, 'Workbook', { ...original, draftScope: 'b'.repeat(43) }, () => assert.fail('Unexpected save'), { draft });
    const foreign = showDrafts(other);
    assert.equal(foreign('select').options.length, 0);
    const reopened = await openEditor(t, 'Workbook', { ...original, version: 'v2' }, () => assert.fail('Unexpected save'), { draft });
    const review = showDrafts(reopened);
    await eventually(() => review('select').options.length === 2, 'Expected both drafts');
    const exported = [];
    reopened.window.URL.createObjectURL = blob => { exported.push(blob); return 'blob:local-draft'; };
    reopened.window.URL.revokeObjectURL = () => {};
    reopened.window.HTMLAnchorElement.prototype.click = () => {};
    draft.authorize(false);
    review('[data-review]').click();
    await eventually(() => review('[data-review-status]').textContent.includes('same account'), 'Expected a revocation result');
    assert.equal(review('textarea').value, '');
    draft.authorize(true);
    review('[data-review]').click();
    await eventually(() => review('textarea').value.includes('Second tab'), 'Expected latest stored text');
    assert.equal(review('[data-restore]').disabled, true);
    assert.equal(review('[data-export]').hidden, false);
    review('[data-export]').click();
    await eventually(() => exported.length === 1, 'Expected explicit export');
    review('[data-discard]').click();
    await eventually(() => draft.records.size === 1, 'Expected only the selected draft to be discarded');
    assert.equal(reopened.requests.length, 0);
});

test('A confirmed ordinary save removes its checkpoint and opting out discards the next checkpoint', async t => {
    const draft = draftFixture();
    const original = draft.view(workbook);
    const edited = 'Confirmed';
    const [, , update] = draftProjection[1];
    const editor = await openEditor(t, 'Workbook', original, () => Response.json({ ...update(original, edited), version: 'v2' }), { draft });
    const dialog = showDrafts(editor);
    dialog('[data-opt-in]').click();
    await eventually(() => dialog('[data-storage-status]').textContent.includes(' is on '), 'Expected storage to be on');
    dialog('form').closest('dialog').close();
    await editor.edit(edited);
    await eventually(() => draft.records.size === 1, 'Expected checkpoint before saving');
    editor.save.click();
    await eventually(() => draft.records.size === 0, 'Expected normal save to remove the stored checkpoint');
    assert.equal(editor.requests.length, 1);
    await editor.edit('Later change');
    await eventually(() => draft.records.size === 1, 'Expected a separate checkpoint after saving again');
    showDrafts(editor);
    dialog('[data-opt-in]').click();
    await eventually(() => draft.records.size === 0, 'Expected opting out to remove the current checkpoint');
});

test('Session protects unsent drafts independently of the save lifecycle', async t => {
    const { window } = new JSDOM('<header class="masthead"><a class="library-link" href="/library">Back</a></header>', {
        url: origin + '/edit/' + id, runScripts: 'outside-only',
    });
    closeAfterTest(t, window);
    t.mock.timers.enable({ apis: ['setTimeout'] });
    Object.assign(window, { setTimeout, clearTimeout });
    const visited = [];
    window.navigation = {
        currentEntry: { index: 1 },
        entries: () => [{ url: library, index: 0, key: 'library' }],
        traverseTo(key) {
            visited.push(key);
            return { committed: Promise.resolve() };
        },
    };
    window.eval(await readAsset('editor-session.js'));
    const pending = Promise.withResolvers();
    let dirty = false;
    let saves = 0;
    const session = window.CellBridgeSession({
        dirty: () => dirty,
        async save() {
            saves++;
            await pending.promise;
            dirty = false;
            return true;
        },
    });
    function unloadBlocked() {
        return !window.dispatchEvent(new window.Event('beforeunload', { cancelable: true }));
    }
    session.setDraftDirty(true);
    assert.equal(unloadBlocked(), true);
    t.mock.timers.tick(1500);
    assert.equal(await session.flush(), true);
    assert.equal(saves, 0);
    window.document.querySelector('.library-link').click();
    await setImmediate();
    assert.deepEqual(visited, []);
    assert.match(window.document.querySelector('.editor-file-status').textContent, /Apply or cancel/);
    assert.equal(unloadBlocked(), true);
    assert.equal(saves, 0);

    dirty = true;
    session.changed();
    t.mock.timers.tick(1500);
    await setImmediate();
    assert.equal(saves, 1);
    const flushed = session.flush();
    pending.resolve();
    assert.equal(await flushed, true);
    assert.equal(unloadBlocked(), true);
    session.setDraftDirty(false);
    assert.equal(unloadBlocked(), false);
    assertNoNode(window.document.querySelector('.editor-file-status'));
    window.document.querySelector('.library-link').click();
    await setImmediate();
    assert.deepEqual(visited, ['library']);
});

function openRecovery(editor) {
    const action = editor.document.querySelector('.editor-recovery-action');
    assert.equal(action.hidden, false);
    action.querySelector('button').click();
    const dialog = editor.document.getElementById('editor-recovery');
    assert.equal(dialog.open, true);
    const [local, comparison] = dialog.querySelectorAll('textarea');
    assert.equal(local.readOnly && comparison.readOnly, true);
    return { dialog, local: local.value, comparison: comparison.value, label: comparison.previousElementSibling.textContent };
}

test('Download waits for new edits and refuses a different saved revision', async t => {
    const data = structuredClone(workbook);
    data.name = 'Budget 2027.xlsx';
    const saved = structuredClone(data);
    saved.sheets[0].cells[0].value = 'updated';
    saved.version = 'v2';
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, 'Workbook', data, () => pending.promise);
    const { window, document } = editor;
    const button = document.getElementById('download-copy');
    const fetch = window.fetch;
    const downloads = [];
    const requests = [];
    window.fetch = (url, options) => {
        const target = new URL(url, window.location);
        if (target.pathname !== '/api/editor/download') return fetch(url, options);
        requests.push(target.searchParams.get('version'));
        return requests.length === 1
            ? new Response('updated file', { headers: { 'Content-Disposition': 'attachment' } })
            : new Response(null, { status: 409 });
    };
    window.URL.createObjectURL = () => 'blob:test';
    window.HTMLAnchorElement.prototype.click = function () { downloads.push(this.download); };
    await editor.edit('updated');
    button.click();
    await setImmediate();
    assert.equal(editor.requests.length, 1);
    assert.deepEqual(requests, []);
    pending.resolve(Response.json(saved));
    await setImmediate();
    assert.deepEqual(requests, ['v2']);
    assert.deepEqual(downloads, [data.name]);
    button.click();
    await setImmediate();
    assert.deepEqual(requests, ['v2', 'v2']);
    assert.deepEqual(downloads, [data.name]);
    assert.match(document.querySelector('.editor-file-status').textContent, /file has changed/);
});

const offlineDraft = 'offline draft';
for (const [name, data, malformed, saved] of [
    ['Word', word, { ...word, paragraphs: [null] },
        { paragraphs: [{ ...word.paragraphs[0], runs: [{ text: offlineDraft, sourceRun: 0 }] }] }],
    ['Workbook', workbook, { ...workbook, sheets: [{ ...workbook.sheets[0], readOnlyRanges: null }] },
        { sheets: [{ ...workbook.sheets[0], cells: [{ ...workbook.sheets[0].cells[0], value: offlineDraft }] }] }],
    ['Slides', slides, { ...slides, deck: { ...slides.deck, slides: [{ shapes: null }] } },
        { deck: { ...slides.deck, slides: [{ shapes: [{ ...slides.deck.slides[0].shapes[0],
            paragraphs: [{ text: offlineDraft, readOnly: false }],
        }] }] } }],
]) {
    test(name + ' retains an offline draft and autosaves it after reconnecting', async t => {
        const editor = await openEditor(t, name, data, () =>
            Response.json({ ...data, ...saved, version: 'v2' }), { fakeTimers: true });
        editor.connection(false);
        await editor.edit(offlineDraft);
        await editor.advance(1500);
        editor.saveShortcut();
        editor.back.click();
        editor.hide();
        await setImmediate();
        assert.equal(editor.text, offlineDraft);
        assert.equal(editor.status.textContent, 'Save blocked');
        assert.equal(editor.status.dataset.state, 'error');
        assert.equal(editor.save.disabled, true);
        assert.deepEqual(editor.requests, []);
        assert.deepEqual(editor.visited, []);
        const recovery = openRecovery(editor);
        assert.match(recovery.local, /offline draft/);
        assert.match(recovery.comparison, /original/);
        assert.equal(recovery.label, 'Original saved state');
        recovery.dialog.close();

        editor.connection(true);
        await editor.advance(1500);
        assert.equal(editor.requests.length, 1);
        assert.equal(editor.text, offlineDraft);
        assert.equal(editor.status.textContent, 'Autosaved');
        assert.equal(editor.document.querySelector('.editor-recovery-action').hidden, true);
    });

    test(name + ' can reconcile a held offline draft with the Save shortcut', async t => {
        const initial = { ...data, presenceScope: 'same-file', mergeScope: 'same-file' };
        const peer = { ...initial, name: 'Renamed file', version: 'v2', csrfToken: 'token-2' };
        const editor = await openEditor(t, name, initial, attempt => attempt === 1
            ? Response.json({ error: 'The file changed.' }, { status: 409 })
            : Response.json({ ...peer, ...saved, version: 'v3' }), { fakeTimers: true });
        editor.connection(false);
        await editor.edit(offlineDraft);
        editor.connection(true, peer);
        await setImmediate();
        await editor.advance(1500);

        const sync = editor.document.querySelector('.editor-sync-status');
        assert.match(sync.textContent, /Use Save to reconcile your edits/);
        assert.equal(editor.text, offlineDraft);
        assert.deepEqual(editor.requests, []);
        assert.equal(editor.save.disabled, false);
        const recovery = openRecovery(editor);
        assert.match(recovery.local, /offline draft/);
        assert.equal(recovery.label, 'Original saved state');
        recovery.dialog.close();
        assert.deepEqual(editor.requests, []);

        editor.saveShortcut();
        await setImmediate();
        assert.deepEqual(editor.requests.map(request => JSON.parse(request.body).version), ['v1', 'v2']);
        assert.equal(editor.text, offlineDraft);
        assert.equal(editor.status.textContent, 'Saved');
    });

    test(name + ' retains local edits after an unusable save response', async t => {
        const editor = await openEditor(t, name, data, () => Response.json(malformed));
        await editor.edit('local draft');
        editor.save.click();
        await setImmediate();
        assert.equal(editor.text, 'local draft');
        assert.equal(editor.status.textContent, 'Reload required');
        assert.equal(editor.save.disabled, true);
        assert.equal(editor.retry.hidden, true);
        assert.match(editor.notice.textContent, /may have saved.*Copy your edits.*reopen/i);

        await editor.edit('later local edit');
        editor.hide();
        editor.saveShortcut();
        editor.back.click();
        await setImmediate();
        assert.equal(editor.text, 'later local edit');
        assert.match(editor.notice.textContent, /Copy your edits.*reopen/i);
        assert.equal(editor.requests.length, 1);
        assert.deepEqual(editor.visited, []);
        const recovery = openRecovery(editor);
        assert.match(recovery.local, /later local edit/);
        assert.match(recovery.comparison, /original/);
        assert.equal(recovery.label, 'Original saved state');
        recovery.dialog.close();
    });

    test(name + ' keeps the original comparison when the conflict read has a different scope', async t => {
        const initial = { ...data, mergeScope: 'same-file' };
        const peer = structuredClone({ ...initial, version: 'v2', mergeScope: 'different-file' });
        if (name === 'Word') peer.paragraphs[0].runs[0].text = 'different file';
        if (name === 'Workbook') peer.sheets[0].cells[0].value = 'different file';
        if (name === 'Slides') peer.deck.slides[0].shapes[0].paragraphs[0].text = 'different file';
        const editor = await openEditor(t, name, initial,
            () => Response.json({ error: 'The file changed.' }, { status: 409 }));
        await editor.edit('local draft');
        editor.connection(true, peer);
        editor.saveShortcut();
        await setImmediate();
        const recovery = openRecovery(editor);
        assert.match(recovery.local, /local draft/);
        assert.match(recovery.comparison, /original/);
        assert.doesNotMatch(recovery.comparison, /different file/);
        assert.equal(recovery.label, 'Original saved state');
        assert.equal(editor.requests.length, 1);
        recovery.dialog.close();
    });

    test(name + ' compares local edits with the existing conflict read without retrying an unsafe merge', async t => {
        const initial = { ...data, mergeScope: 'same-file' };
        const peer = structuredClone({ ...initial, version: 'v2', csrfToken: 'secret-peer-token' });
        if (name === 'Word') peer.paragraphs[0].runs[0].text = 'peer edit';
        if (name === 'Workbook') peer.sheets[0].cells[0].value = 'peer edit';
        if (name === 'Slides') peer.deck.slides[0].shapes[0].paragraphs[0].text = 'peer edit';
        const editor = await openEditor(t, name, initial,
            () => Response.json({ error: 'The file changed.' }, { status: 409 }));
        await editor.edit('local draft');
        editor.connection(true, peer);
        editor.saveShortcut();
        await setImmediate();
        const recovery = openRecovery(editor);
        assert.match(recovery.local, /local draft/);
        assert.match(recovery.comparison, /peer edit/);
        assert.match(recovery.label, /Latest saved state from the conflict check/);
        assert.doesNotMatch(recovery.local + recovery.comparison, /secret-peer-token|same-file/);
        assert.equal(editor.requests.length, 1);
        recovery.dialog.close();
    });

    test(name + ' requires reopening after a save receives an opaque redirect', async t => {
        const pending = Promise.withResolvers();
        const editor = await openEditor(t, name, data, () => pending.promise);
        await editor.edit('local draft');
        editor.hide();
        await setImmediate();
        assert.equal(editor.requests.length, 1);
        editor.connection(false);
        editor.back.click();
        pending.resolve(Object.defineProperty(Response.error(), 'type', { value: 'opaqueredirect' }));
        await setImmediate();

        assert.equal(editor.status.textContent, 'Reload required');
        assert.equal(editor.save.disabled, true);
        assert.equal(editor.retry.hidden, true);
        assert.match(editor.notice.textContent, /may have saved.*Copy your edits.*reopen/i);
        assert.equal(editor.text, 'local draft');
        assert.equal(editor.requests[0].redirect, 'manual');

        editor.connection(true);
        await editor.edit('later local edit');
        editor.hide();
        editor.saveShortcut();
        editor.back.click();
        await setImmediate();
        assert.equal(editor.text, 'later local edit');
        assert.equal(editor.requests.length, 1);
        assert.deepEqual(editor.visited, []);
    });

    test(name + ' allows a manual retry after a lock rejection', async t => {
        const editor = await openEditor(t, name, data, attempt => Response.json(
            { error: 'The file is locked.' }, { status: attempt === 1 ? 423 : 409 }));
        await editor.edit('local draft');
        editor.saveShortcut();
        await setImmediate();
        assert.equal(editor.status.textContent, 'Save failed');
        assert.match(editor.notice.textContent, /locked/i);
        assert.equal(editor.save.disabled, false);

        editor.saveShortcut();
        await setImmediate();
        assert.equal(editor.requests.length, 2);
        assert.equal(editor.text, 'local draft');
        assert.match(editor.notice.textContent, /Copy your (changes|edits) before reloading/i);
        assert.equal(editor.save.disabled, name !== 'Workbook');
    });
}

for (const [name, data] of [['Word', word], ['Slides', slides]]) {
    test(name + ' shows a stale session warning and preserves edits when Save is blocked', async t => {
        const editor = await openEditor(t, name, { ...data, presenceScope: 'expired' },
            () => assert.fail('Unexpected write'), { fakeTimers: true });
        const { document, window, status, save } = editor;
        await editor.edit('local draft');
        assert.equal(save.disabled, false);
        const fetch = window.fetch;
        window.fetch = (url, options) => String(url).endsWith('/presence')
            ? new Response(null, { status: 409 }) : fetch(url, options);
        editor.connection(true);
        await setImmediate();
        const warning = document.querySelector('.editor-sync-status');
        assert.equal(warning.getAttribute('role'), 'status');
        assert.match(warning.textContent, /^Saving is blocked\. This editing session changed on the server\./);
        assert.match(warning.textContent, /copy .* before reopening/i);
        const reopen = document.querySelector('.editor-reopen');
        assert.equal(reopen.hidden, false);
        assert.equal(reopen.href, window.location.href);
        assert.equal(reopen.target, '_blank');
        assert.equal(reopen.rel, 'noopener');
        assert.equal(warning.hasAttribute('data-save-blocked'), true);
        assert.equal(status.textContent, 'Save blocked');
        assert.equal(status.dataset.state, 'error');
        assert.equal(save.disabled, true);

        await editor.edit('more local text');
        const focus = document.activeElement;
        editor.saveShortcut();
        assert.equal(warning.hasAttribute('data-save-attempt'), true);
        assertSameNode(document.activeElement, focus);
        assertNoNode(document.querySelector('dialog[open]'));
        await editor.advance(1500);
        assert.equal(warning.hasAttribute('data-save-attempt'), false);
        assert.equal(status.textContent, 'Save blocked');
        assert.equal(save.disabled, true);
        assert.equal(editor.text, 'more local text');
        assert.deepEqual(editor.requests, []);
        assert.match(openRecovery(editor).local, /more local text/);
    });
}

test('Word preserves an offline review draft until the user submits it online', async t => {
    const editor = await openEditor(t, 'Word', { ...word, canReview: true }, () =>
        Response.json({ ...word, canReview: true, version: 'v2' }), { fakeTimers: true });
    const { document, window } = editor;
    editor.connection(false);
    document.getElementById('add-comment').click();
    const draft = document.getElementById('review-text');
    draft.value = 'Offline comment';
    draft.dispatchEvent(new window.Event('input', { bubbles: true }));
    const submit = document.getElementById('review-submit');
    assert.equal(submit.disabled, false);
    submit.click();
    await setImmediate();
    assert.deepEqual(editor.requests, []);
    assert.equal(draft.value, 'Offline comment');
    assert.match(editor.notice.textContent, /offline/i);

    editor.connection(true);
    await editor.advance(1500);
    assert.deepEqual(editor.requests, []);
    submit.click();
    await setImmediate();
    assert.equal(editor.requests.length, 1);
    assert.equal(JSON.parse(editor.requests[0].body).review.text, 'Offline comment');
    assert.equal(document.getElementById('review-form').hidden, true);
});

test('Workbook recovery exports the local formula and formatting only on request', async t => {
    const editor = await openEditor(t, 'Workbook', workbook,
        () => Response.json({ error: 'The file is locked.' }, { status: 423 }));
    await editor.edit('=SUM(B1:B2)');
    editor.document.getElementById('bold').click();
    editor.saveShortcut();
    await setImmediate();
    const writes = [];
    Object.defineProperty(editor.window.navigator, 'clipboard', {
        value: { async writeText(value) { writes.push(value); } },
    });
    const downloads = [];
    editor.window.Blob = Blob;
    editor.window.URL.createObjectURL = blob => { downloads.push(blob); return 'blob:recovery'; };
    editor.window.URL.revokeObjectURL = () => {};
    editor.window.HTMLAnchorElement.prototype.click = function () {
        assert.equal(this.download, 'cellbridge-local-edits.txt');
        assert.equal(this.href, 'blob:recovery');
    };

    const recovery = openRecovery(editor);
    assert.match(recovery.local, /Sheet1 · A1\nFormula: =SUM\(B1:B2\)\nFormat: bold/);
    assert.match(recovery.comparison, /Value: original\nFormat: regular weight/);
    assert.deepEqual(writes, []);
    assert.deepEqual(downloads, []);
    const heading = recovery.dialog.querySelector('[autofocus]');
    assert.equal(heading.id, recovery.dialog.getAttribute('aria-labelledby'));
    assert.equal(heading.tabIndex, -1);
    const copy = recovery.dialog.querySelector('[data-copy]');
    const download = recovery.dialog.querySelector('[data-download]');
    assert.equal(copy.textContent, 'Copy local edits');
    assert.equal(download.textContent, 'Download local edits');
    copy.click();
    download.click();
    await setImmediate();
    assert.deepEqual(writes, [recovery.local]);
    assert.equal(downloads[0].type, 'text/plain;charset=utf-8');
    assert.deepEqual(await Promise.all(downloads.map(blob => blob.text())), [recovery.local]);
    assert.equal(editor.requests.length, 1);
    recovery.dialog.scrollTop = 93;
    recovery.dialog.close();
    assert.equal(recovery.dialog.querySelector('textarea').value, '');
    openRecovery(editor);
    assert.equal(recovery.dialog.scrollTop, 0);
    recovery.dialog.close();
});

test('A queued recovery close preserves reopened comparisons and clears them when closed', async t => {
    const editor = await openEditor(t, 'Workbook', workbook,
        () => Response.json({ error: 'The file is locked.' }, { status: 423 }));
    await editor.edit('local draft');
    editor.saveShortcut();
    await setImmediate();
    const { dialog } = openRecovery(editor);
    const [local, comparison] = dialog.querySelectorAll('textarea');
    const feedback = dialog.querySelector('[role="status"]');

    // The browser clears open before it dispatches the close event.
    dialog.open = false;
    openRecovery(editor);
    dialog.dispatchEvent(new editor.window.Event('close'));
    assert.match(local.value, /Value: local draft/);
    assert.match(comparison.value, /Value: original/);

    feedback.textContent = 'Local edits copied.';
    dialog.close();
    assert.equal(local.value, '');
    assert.equal(comparison.value, '');
    assert.equal(feedback.textContent, '');
});

test('Stale clipboard results leave reopened recovery feedback and focus alone', async t => {
    const editor = await openEditor(t, 'Workbook', workbook,
        () => Response.json({ error: 'The file is locked.' }, { status: 423 }));
    await editor.edit('local draft');
    editor.saveShortcut();
    await setImmediate();
    const copied = Promise.withResolvers();
    const denied = Promise.withResolvers();
    const writes = [copied.promise, denied.promise];
    Object.defineProperty(editor.window.navigator, 'clipboard', {
        value: { writeText: () => writes.shift() },
    });
    const { dialog } = openRecovery(editor);
    const copy = dialog.querySelector('[data-copy]');
    const feedback = dialog.querySelector('[role="status"]');
    const local = dialog.querySelector('textarea');
    const focus = t.mock.method(local, 'focus');
    const select = t.mock.method(local, 'select');
    copy.click();
    copy.click();
    dialog.close();
    openRecovery(editor);

    copied.resolve();
    await setImmediate();
    assert.equal(feedback.textContent, '');
    denied.reject(new Error('Clipboard access denied'));
    await setImmediate();
    assert.equal(feedback.textContent, '');
    assert.equal(focus.mock.callCount(), 0);
    assert.equal(select.mock.callCount(), 0);
    dialog.close();
});

test('Word recovery describes run formatting and keeps the separate plain text action', async t => {
    const data = structuredClone(word);
    data.paragraphs[0].runs[0].bold = true;
    const editor = await openEditor(t, 'Word', data,
        () => Response.json({ error: 'The file is locked.' }, { status: 423 }));
    await editor.edit('bold local draft');
    editor.saveShortcut();
    await setImmediate();
    const recovery = openRecovery(editor);
    assert.match(recovery.local, /Paragraph 1 · normal, left aligned\nbold local draft\n  bold: "bold local draft"/);
    assert.match(recovery.comparison, /bold: "original"/);
    assert.equal(editor.document.getElementById('copy-text').hidden, false);
    recovery.dialog.close();
});

test('Slides recovery describes a rejected object transform and its original bounds', async t => {
    const editor = await openEditor(t, 'Slides', slides,
        () => Response.json({ error: 'The file changed.' }, { status: 409 }));
    const box = editor.document.querySelector('#canvas .selectable');
    const { window } = editor;
    box.focus();
    box.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'ArrowRight', bubbles: true }));
    await setImmediate();
    const recovery = openRecovery(editor);
    assert.match(recovery.local, /Slide 1 · Object 1\nTransform\nx 1 pt, y 0 pt, width 50 pt, height 50 pt/);
    assert.match(recovery.comparison, /x 0 pt, y 0 pt, width 50 pt, height 50 pt/);
    assert.equal(editor.requests.length, 1);
    recovery.dialog.close();
});

test('Slides reuse a matching revision image array and accept a full fallback', async t => {
    const data = structuredClone(slides);
    const url = 'data:image/png;base64,AA==';
    const firstDigest = 'A'.repeat(64);
    const secondDigest = 'B'.repeat(64);
    data.imageDigest = firstDigest;
    data.deck.images = [url];
    data.deck.slides[0].shapes.push({
        id: 2, x: 50, y: 50, width: 50, height: 50, fontSize: 10,
        drawing: { image: 0, rotation: 0 }, paragraphs: [],
    });
    const editor = await openEditor(t, 'Slides', data, attempt => {
        const saved = structuredClone(data);
        saved.version = 'saved-' + attempt;
        saved.deck.slides[0].shapes[0].paragraphs[0].text = 'edit ' + attempt;
        saved.imageDigest = attempt === 1 ? firstDigest : secondDigest;
        saved.imagesReused = attempt !== 2;
        if (saved.imagesReused) delete saved.deck.images;
        return Response.json(saved);
    });
    for (const [index, digest] of [firstDigest, firstDigest, secondDigest].entries()) {
        await editor.edit('edit ' + (index + 1));
        editor.saveShortcut();
        await setImmediate();
        assert.equal(editor.status.textContent, 'Saved');
        assert.equal(editor.requests[index].headers['X-CellBridge-Image-Digest'], digest);
        assert.equal(editor.document.querySelector('#canvas img').getAttribute('src'), url);
    }
});
