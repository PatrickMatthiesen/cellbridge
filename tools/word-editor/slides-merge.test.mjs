import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [markup, sessionScript, slidesScript] = await Promise.all(
    ['Slides.html', 'editor-session.js', 'slides.js'].map(name => readFile(new URL(name, assets), 'utf8')));

const shape = paragraphs => ({
    id: 1, x: 0, y: 0, width: 50, height: 50, fontSize: 10, bold: false, color: null,
    paragraphs: paragraphs.map(text => ({ text, readOnly: false })),
});

function revision(version, texts = ['Title', 'Detail', 'Footer', 'Another slide']) {
    return {
        name: 'Presentation', version, csrfToken: `token-${version}`, canEdit: true, mergeScope: 'deck-scope',
        deck: {
            width: 100, height: 100, readOnly: false,
            slides: [texts.slice(0, 3), texts.slice(3)].map(paragraphs => ({
                shapes: [shape(paragraphs)], hasUnsupportedContent: false,
            })),
        },
    };
}

const conflict = () => Response.json({ error: 'The presentation changed.' }, { status: 409 });
const get = { method: 'GET' };
const change = (paragraph, text) => ({ slide: 0, shape: 1, paragraph, text });
const post = (version, ...changes) => ({ method: 'POST', token: `token-${version}`, body: { version, changes } });
const presenceRevision = (version, texts) => ({ ...revision(version, texts), presenceScope: 'presence-deck' });

const firstSlide = [256, 'First slide'];
const secondSlide = [257, 'Second slide'];
const thirdSlide = [258, 'Third slide'];

function identifiedRevision(version, slides = [firstSlide, secondSlide, thirdSlide]) {
    const data = presenceRevision(version);
    data.deck.slides = slides.map(([slideId, text]) => ({
        slideId, shapes: [shape([text])], hasUnsupportedContent: false,
    }));
    return data;
}

function placeholderShape(role, id = role, text = '') {
    const title = role === -1;
    return {
        ...shape([text]), id, role, x: 7.5, y: title ? 10 : 31, width: 85, height: title ? 18 : 55,
        fontSize: title ? 40 : 24, bold: title,
    };
}

async function openEditor(t, responders, { collaboration = false } = {}) {
    const { window } = new JSDOM(markup.replace('{{apiUrl}}', '/api/slides'), {
        url: 'https://cellbridge.test/slides', runScripts: 'outside-only', pretendToBeVisual: collaboration,
    });
    t.after(() => window.close());
    if (collaboration) {
        t.mock.timers.enable({ apis: ['setTimeout', 'setInterval'] });
        Object.assign(window, { setTimeout, clearTimeout, setInterval, clearInterval });
    }
    const { document } = window;
    const byId = id => document.getElementById(id);
    const fields = () => [...document.querySelectorAll('#canvas textarea')];
    const requests = [];
    const presenceRequests = [];
    const refreshSignals = [];
    let snapshot;
    let peerVersion = responders[0]?.version;
    let online = true;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    const unexpected = [];
    t.after(() => assert.deepEqual(unexpected, []));
    window.TextEncoder = TextEncoder;
    window.fetch = (url, options) => {
        if (collaboration && new URL(url, window.location.href).pathname === '/api/slides/presence') {
            presenceRequests.push(options.method);
            return Response.json({ version: peerVersion, canWrite: true, collaborators: [{ name: 'Peer' }] });
        }
        if (options.signal) refreshSignals.push(options.signal);
        const request = options.method === 'POST' ? {
            method: options.method, token: options.headers['X-CellBridge-CSRF'], body: JSON.parse(options.body),
        } : get;
        const reply = responders[requests.length];
        requests.push(request);
        if (typeof reply === 'function') return reply();
        if (reply instanceof Response) return reply;
        if (reply) return Response.json(reply);
        unexpected.push(request);
        throw new Error('Unexpected request');
    };
    window.eval(sessionScript);
    if (collaboration) {
        const createSession = window.CellBridgeSession;
        window.CellBridgeSession = options => {
            const session = createSession(options);
            const collaborate = session.collaborate;
            session.collaborate = options => {
                snapshot = options.snapshot;
                collaborate(options);
            };
            return session;
        };
    }
    window.eval(slidesScript);
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Saved');
    return {
        requests, presenceRequests, refreshSignals, document, byId, fields, snapshot,
        connection(connected, version = peerVersion) {
            online = connected;
            peerVersion = version;
            window.dispatchEvent(new window.Event(online ? 'online' : 'offline'));
        },
        async advance(ms, version = peerVersion) {
            peerVersion = version;
            t.mock.timers.tick(ms);
            await setImmediate();
        },
        values: () => fields().map(field => field.value),
        thumbnail: slide => document.querySelectorAll('#thumbnails button .slide')[slide].textContent,
        edit(paragraph, text) {
            const field = fields()[paragraph];
            field.focus();
            field.value = text;
            field.dispatchEvent(new window.Event('input', { bubbles: true }));
            field.blur();
        },
        save() {
            document.dispatchEvent(new window.KeyboardEvent('keydown', { key: 's', ctrlKey: true }));
        },
        hide() {
            Object.defineProperty(document, 'visibilityState', { value: 'hidden' });
            document.dispatchEvent(new window.Event('visibilitychange'));
        },
    };
}

test('Slides refreshes a clean view and preserves the current slide, focus, selection and scroll', async t => {
    const remote = presenceRevision('v2', ['Title', 'Remote detail', 'Footer', 'Peer second slide']);
    remote.deck.slides[1].shapes.unshift({
        ...remote.deck.slides[1].shapes[0], id: 2, paragraphs: [{ text: 'Peer note', readOnly: true }],
    });
    const editor = await openEditor(t, [presenceRevision('v1'), remote], { collaboration: true });
    editor.byId('next').click();
    editor.edit(0, 'Temporary draft');
    editor.edit(0, 'Another slide');
    editor.edit(0, 'Another draft');
    editor.byId('undo').click();
    assert.equal(editor.byId('undo').disabled, false);
    assert.equal(editor.byId('redo').disabled, false);
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(1, 5, 'backward');
    const rail = editor.byId('thumbnails');
    const stage = editor.byId('canvas').parentElement;
    rail.scrollTop = 34;
    stage.scrollLeft = 18;
    stage.scrollTop = 27;

    await editor.advance(5000, 'v2');

    assert.deepEqual(editor.requests, [get, get]);
    assert.equal(editor.refreshSignals.length, 1);
    assert.equal(editor.refreshSignals[0].aborted, false);
    assert.equal(editor.byId('position').value, 'Slide 2 of 2');
    assert.equal(rail.children[1].getAttribute('aria-current'), 'true');
    assert.equal(editor.thumbnail(0), 'TitleRemote detailFooter');
    assert.deepEqual(editor.values(), ['Peer second slide']);
    const [replacement] = editor.fields();
    assert.equal(editor.document.activeElement, replacement);
    assert.deepEqual([replacement.selectionStart, replacement.selectionEnd, replacement.selectionDirection], [1, 5, 'backward']);
    assert.deepEqual([rail.scrollTop, stage.scrollLeft, stage.scrollTop], [34, 18, 27]);
    assert.equal(editor.byId('undo').disabled, true);
    assert.equal(editor.byId('redo').disabled, true);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides keeps the focused field when a preceding slide is deleted', async t => {
    const remote = identifiedRevision('v2', [[257, 'Peer second slide'], thirdSlide]);
    const editor = await openEditor(t, [identifiedRevision('v1'), remote], { collaboration: true });
    editor.byId('next').click();
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(1, 5, 'backward');

    await editor.advance(5000, 'v2');

    assert.equal(editor.byId('position').value, 'Slide 1 of 2');
    const [replacement] = editor.fields();
    assert.equal(replacement.value, 'Peer second slide');
    assert.equal(editor.document.activeElement, replacement);
    assert.deepEqual([replacement.selectionStart, replacement.selectionEnd, replacement.selectionDirection], [1, 5, 'backward']);
});

for (const [label, fieldIndex, remoteShapes] of [
    ['title', 0, [
        { ...placeholderShape(-1, 4, 'Unrelated text box'), role: null },
        { ...placeholderShape(-1, 2, 'Peer title'), x: 12 },
        placeholderShape(-2),
    ]],
    ['body', 1, [
        placeholderShape(-1, 2, 'Peer title'),
        { ...placeholderShape(-2, 4, 'Unrelated text box'), role: null },
        placeholderShape(-2, 3, 'Peer body'),
    ]],
]) {
    test(`Slides keeps focus and caret when a peer first fills the ${label}`, async t => {
        const original = identifiedRevision('v1', [firstSlide, secondSlide]);
        const remote = identifiedRevision('v2', [secondSlide, firstSlide]);
        original.deck.slides[0].shapes = [placeholderShape(-1), placeholderShape(-2)];
        remote.deck.slides[1].shapes = remoteShapes;
        const editor = await openEditor(t, [original, remote], { collaboration: true });
        const field = editor.fields()[fieldIndex];
        field.focus();
        field.setSelectionRange(0, 0);

        await editor.advance(5000, 'v2');

        assert.equal(editor.byId('position').value, 'Slide 2 of 2');
        const replacement = editor.fields().find(field => field.value === `Peer ${label}`);
        assert.ok(replacement);
        assert.equal(editor.document.activeElement, replacement);
        assert.deepEqual([replacement.selectionStart, replacement.selectionEnd], [0, 0]);
    });
}

for (const [label, slideId, shapes] of [
    ['an unrelated text box has the same bounds', firstSlide[0], [
        { ...placeholderShape(-1, 2, 'Unrelated text box'), role: null },
    ]],
    ['the role is ambiguous', firstSlide[0], [
        placeholderShape(-1, 2, 'Peer title'),
        { ...placeholderShape(-1, 3, 'Another title'), x: 12 },
    ]],
    ['a matching role appears on a replacement slide', secondSlide[0], [placeholderShape(-1, 2, 'Peer title')]],
    ['the refreshed slide has no stable ID', undefined, [placeholderShape(-1, 2, 'Peer title')]],
]) {
    test(`Slides focuses the canvas when ${label}`, async t => {
        const original = identifiedRevision('v1', [firstSlide]);
        const remote = identifiedRevision('v2', [[slideId, '']]);
        original.deck.slides[0].shapes = [placeholderShape(-1), placeholderShape(-2)];
        remote.deck.slides[0].shapes = shapes;
        const editor = await openEditor(t, [original, remote], { collaboration: true });
        editor.fields()[0].focus();

        await editor.advance(5000, 'v2');

        assert.equal(editor.document.activeElement, editor.byId('canvas'));
    });
}

test('Slides tracks the active slide and focused thumbnail independently when a slide moves', async t => {
    const remote = identifiedRevision('v2', [secondSlide, thirdSlide, firstSlide]);
    const editor = await openEditor(t, [identifiedRevision('v1'), remote], { collaboration: true });
    editor.byId('next').click();
    const rail = editor.byId('thumbnails');
    rail.children[0].focus();

    await editor.advance(5000, 'v2');

    assert.equal(editor.byId('position').value, 'Slide 1 of 3');
    assert.equal(rail.children[0].getAttribute('aria-current'), 'true');
    assert.equal(editor.document.activeElement, rail.children[2]);
    assert.equal(editor.thumbnail(2), 'First slide');
});

for (const [label, original, remote, selectedText] of [
    ['at the same position', [firstSlide, secondSlide, thirdSlide], [firstSlide, thirdSlide], 'Third slide'],
    ['at the clamped position', [firstSlide, secondSlide], [firstSlide], 'First slide'],
]) {
    test(`Slides focuses the canvas ${label} when the active slide is deleted`, async t => {
        const editor = await openEditor(t, [identifiedRevision('v1', original), identifiedRevision('v2', remote)],
            { collaboration: true });
        editor.byId('next').click();
        editor.fields()[0].focus();

        await editor.advance(5000, 'v2');

        assert.equal(editor.byId('position').value, `Slide ${remote.length} of ${remote.length}`);
        assert.deepEqual(editor.values(), [selectedText]);
        assert.equal(editor.document.activeElement, editor.byId('canvas'));
    });
}

test('Slides keeps focus when a peer moves an appended slide and fills its body', async t => {
    const appended = [258, 'Added slide title'];
    const saved = identifiedRevision('v2', [firstSlide, secondSlide, appended]);
    const remote = identifiedRevision('v3', [appended, firstSlide, secondSlide]);
    const title = placeholderShape(-1, 2, appended[1]);
    saved.deck.slides[2].shapes = [title, placeholderShape(-2)];
    remote.deck.slides[0].shapes = [title, placeholderShape(-2, 3, 'Peer body')];
    const editor = await openEditor(t, [identifiedRevision('v1', [firstSlide, secondSlide]), saved, remote],
        { collaboration: true });
    editor.byId('new-slide').click();
    editor.edit(0, appended[1]);
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(2, 6);
    editor.save();
    await setImmediate();

    assert.equal(editor.byId('save-status').textContent, 'Saved');
    assert.equal(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 6]);
    editor.fields()[1].focus();

    await editor.advance(5000, 'v3');

    assert.deepEqual(editor.requests, [get, post('v1',
        { slide: 2, shape: 0, paragraph: 0, text: '' },
        { slide: 2, shape: -1, paragraph: 0, text: appended[1] }), get]);
    assert.equal(editor.byId('position').value, 'Slide 1 of 3');
    const [, replacement] = editor.fields();
    assert.equal(replacement.value, 'Peer body');
    assert.equal(editor.document.activeElement, replacement);
    assert.deepEqual([replacement.selectionStart, replacement.selectionEnd], [0, 0]);
});

test('Slides keeps a dirty draft when presence reports a peer update', async t => {
    const editor = await openEditor(t, [presenceRevision('v1')], { collaboration: true });
    await editor.advance(4500);
    const previousPolls = editor.presenceRequests.length;
    editor.edit(0, 'Local draft');

    await editor.advance(500, 'v2');

    assert.deepEqual(editor.presenceRequests.slice(previousPolls), ['POST']);
    assert.deepEqual(editor.requests, [get]);
    assert.deepEqual(editor.values(), ['Local draft', 'Detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
});

test('Slides leaves a textarea alone while its input has yet to reach the deck', async t => {
    const editor = await openEditor(t, [presenceRevision('v1')], { collaboration: true });
    const [field] = editor.fields();
    field.focus();
    field.value = 'Pending input';

    await editor.advance(5000, 'v2');

    assert.deepEqual(editor.requests, [get]);
    assert.equal(editor.document.activeElement, field);
    assert.equal(field.value, 'Pending input');
});

test('Slides skips presence when the initial deck has no presence scope', async t => {
    const editor = await openEditor(t, [revision('v1')], { collaboration: true });
    await editor.advance(5000, 'v2');

    assert.deepEqual(editor.presenceRequests, []);
    assert.deepEqual(editor.requests, [get]);
});

test('Slides passes the document write grant through to collaboration after GET and save', async t => {
    const original = presenceRevision('v1');
    const saved = { ...presenceRevision('v2', ['Local title', 'Detail', 'Footer', 'Another slide']), canWrite: true };
    saved.deck.readOnly = true;
    const editor = await openEditor(t, [original, saved], { collaboration: true });
    assert.equal(editor.snapshot().canWrite, undefined);
    assert.equal(editor.snapshot().canEdit, true);

    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title'))]);
    assert.equal(editor.snapshot().canWrite, true);
    assert.equal(editor.snapshot().canEdit, false);
});

test('Slides keeps local edits made during a peer refresh', async t => {
    const fresh = Promise.withResolvers();
    const editor = await openEditor(t, [presenceRevision('v1'), () => fresh.promise], { collaboration: true });
    await editor.advance(5000, 'v2');
    assert.deepEqual(editor.requests, [get, get]);

    editor.edit(0, 'Local draft');
    fresh.resolve(Response.json(presenceRevision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide'])));
    await setImmediate();

    assert.deepEqual(editor.requests, [get, get]);
    assert.deepEqual(editor.values(), ['Local draft', 'Detail', 'Footer']);
    assert.equal(editor.byId('undo').disabled, false);
    assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
});

for (const delay of ['409 response', 'reconciliation GET']) {
    test(`Slides holds an offline draft after a delayed autosave ${delay}`, async t => {
        const pending = Promise.withResolvers();
        const remote = presenceRevision('v2', ['Title', 'Detail', 'Peer footer', 'Another slide']);
        const merged = ['Local title', 'Offline detail', 'Peer footer', 'Another slide'];
        const delayedRead = delay === 'reconciliation GET';
        const autosaveReplies = delayedRead ? [conflict, () => pending.promise] : [() => pending.promise];
        const editor = await openEditor(t, [
            presenceRevision('v1'), ...autosaveReplies, conflict, remote, presenceRevision('v3', merged),
        ], { collaboration: true });
        const autosaveRequests = [get, post('v1', change(0, 'Local title'))];
        if (delayedRead) autosaveRequests.push(get);
        const save = editor.byId('save');
        const syncStatus = editor.document.querySelector('.editor-sync-status');

        editor.edit(0, 'Local title');
        await editor.advance(1500);
        assert.deepEqual(editor.requests, autosaveRequests);
        assert.equal(editor.byId('save-status').dataset.state, 'saving');

        editor.connection(false);
        editor.edit(1, 'Offline detail');
        editor.connection(true, remote.version);
        await setImmediate();
        assert.match(syncStatus.textContent, /Use Save to reconcile your edits/);
        assert.deepEqual(editor.requests, autosaveRequests);

        pending.resolve(delayedRead ? Response.json(remote) : conflict());
        await setImmediate();
        await editor.advance(1500);

        assert.deepEqual(editor.requests, autosaveRequests);
        assert.deepEqual(editor.values(), ['Local title', 'Offline detail', 'Footer']);
        assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
        assert.match(syncStatus.textContent, /Use Save to reconcile your edits/);
        assert.equal(save.disabled, false);

        save.click();
        await setImmediate();

        assert.deepEqual(editor.requests, [
            ...autosaveRequests, post('v1', change(0, 'Local title'), change(1, 'Offline detail')), get,
            post('v2', change(0, 'Local title'), change(1, 'Offline detail')),
        ]);
        assert.deepEqual(editor.values(), merged.slice(0, 3));
        assert.equal(editor.byId('save-status').textContent, 'Saved');
        assert.doesNotMatch(syncStatus.textContent, /Use Save to reconcile your edits/);
    });
}

test('Slides merges disjoint paragraphs and removes stale undo and redo entries', async t => {
    const remote = ['Title', 'Remote detail', 'Remote footer', 'Remote second slide'];
    const saved = ['Local title', ...remote.slice(1)];
    const editor = await openEditor(t, [revision('v1'), conflict, revision('v2', remote), revision('v3', saved)]);
    editor.edit(0, 'Local title');
    editor.edit(1, 'Temporary detail');
    editor.edit(1, 'Detail');
    editor.edit(2, 'Temporary footer');
    editor.byId('undo').click();
    assert.equal(editor.byId('redo').disabled, false);

    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get, post('v2', change(0, 'Local title'))]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    assert.deepEqual(editor.values(), saved.slice(0, 3));
    assert.equal(editor.thumbnail(1), 'Remote second slide');
    assert.equal(editor.byId('redo').disabled, true);
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), remote.slice(0, 3));
});

test('Slides preserves edits made during the retry for the next save', async t => {
    const retry = Promise.withResolvers();
    const editor = await openEditor(t, [
        revision('v1'), conflict, revision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide']),
        () => retry.promise, revision('v4', ['Later title', 'Later detail', 'Footer', 'Another slide']),
    ]);
    editor.edit(0, 'Local title');
    editor.edit(1, 'Discarded local detail');
    editor.byId('undo').click();
    assert.equal(editor.byId('redo').disabled, false);
    editor.hide();
    await setImmediate();
    assert.deepEqual(editor.values(), ['Local title', 'Remote detail', 'Footer']);
    assert.equal(editor.byId('redo').disabled, true);

    editor.edit(0, 'Later title');
    editor.edit(1, 'Later detail');
    retry.resolve(Response.json(revision('v3', ['Local title', 'Remote detail', 'Footer', 'Another slide'])));
    await setImmediate();
    assert.deepEqual(editor.values(), ['Later title', 'Later detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [
        get, post('v1', change(0, 'Local title')), get, post('v2', change(0, 'Local title')),
        post('v3', change(0, 'Later title'), change(1, 'Later detail')),
    ]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides refuses an overlapping paragraph edit', async t => {
    const fresh = revision('v2', ['Remote title', 'Detail', 'Footer', 'Another slide']);
    const editor = await openEditor(t, [revision('v1'), conflict, fresh]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get]);
    assert.deepEqual(editor.values(), ['Local title', 'Detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.match(editor.byId('message').textContent, /Copy your edits before reloading/);
});

test('Slides refuses an overlapping edit made during the fresh read', async t => {
    const fresh = Promise.withResolvers();
    const editor = await openEditor(t, [revision('v1'), conflict, () => fresh.promise]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();
    editor.edit(1, 'Later local detail');
    fresh.resolve(Response.json(revision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide'])));
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get]);
    assert.deepEqual(editor.values(), ['Local title', 'Later local detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

for (const [label, original, remote] of [
    ['a moved and edited duplicate paragraph', ['Same', 'Same', 'Footer'], ['Same', 'Remote edit', 'Footer']],
    ['identical text at multiple target positions', ['Same', 'Same', 'Footer'], ['Same', 'Same', 'Footer']],
    ['a new copy of the target text', ['Title', 'Detail', 'Footer'], ['Title', 'Title', 'Footer']],
    ['reordered paragraphs in the edited shape', ['Title', 'Detail', 'Footer'], ['Title', 'Footer', 'Detail']],
]) {
    test(`Slides refuses a retry for ${label}`, async t => {
        const editor = await openEditor(t, [
            revision('v1', [...original, 'Another slide']), conflict, revision('v2', [...remote, 'Another slide']),
        ]);
        editor.edit(0, 'Local edit');
        editor.save();
        await setImmediate();

        assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local edit')), get]);
        assert.deepEqual(editor.values(), ['Local edit', ...original.slice(1)]);
        assert.equal(editor.byId('save-status').textContent, 'Reload required');
        assert.match(editor.byId('message').textContent, /Copy your edits before reloading/);
    });
}

test('Slides refuses an ambiguous edit made during the fresh read', async t => {
    const fresh = Promise.withResolvers();
    const editor = await openEditor(t, [
        revision('v1', ['Same', 'Same', 'Footer', 'Another slide']), conflict, () => fresh.promise,
    ]);
    editor.edit(2, 'Local footer');
    editor.save();
    await setImmediate();
    editor.edit(0, 'Later local edit');
    fresh.resolve(Response.json(revision('v2', ['Same', 'Remote edit', 'Footer', 'Another slide'])));
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(2, 'Local footer')), get]);
    assert.deepEqual(editor.values(), ['Later local edit', 'Same', 'Local footer']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

for (const [label, modify] of [
    ['a different merge scope', fresh => { fresh.mergeScope = 'different-deck'; }],
    ['a read-only view', fresh => { fresh.canEdit = false; }],
    ['a changed slide layout', fresh => { fresh.deck.slides[0].shapes[0].x++; }],
    ['a changed paragraph count', fresh => { fresh.deck.slides[0].shapes[0].paragraphs.pop(); }],
]) {
    test(`Slides refuses a retry for ${label}`, async t => {
        const fresh = revision('v2');
        modify(fresh);
        const editor = await openEditor(t, [revision('v1'), conflict, fresh]);
        editor.edit(0, 'Local title');
        editor.save();
        await setImmediate();

        assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get]);
        assert.equal(editor.values()[0], 'Local title');
        assert.equal(editor.byId('save-status').textContent, 'Reload required');
    });
}

test('Slides does not rebase a local append', async t => {
    const editor = await openEditor(t, [revision('v1'), conflict, revision('v2')]);
    editor.byId('new-slide').click();
    editor.edit(0, 'Added slide title');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1',
        { slide: 2, shape: 0, paragraph: 0, text: '' },
        { slide: 2, shape: -1, paragraph: 0, text: 'Added slide title' }), get]);
    assert.equal(editor.values()[0], 'Added slide title');
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides skips the fresh read when the original view has no merge scope', async t => {
    const original = revision('v1');
    delete original.mergeScope;
    const editor = await openEditor(t, [original, conflict]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title'))]);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides stops after a second conflict', async t => {
    const editor = await openEditor(t, [revision('v1'), conflict, revision('v2'), conflict]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();
    editor.save();
    editor.hide();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get, post('v2', change(0, 'Local title'))]);
    assert.equal(editor.values()[0], 'Local title');
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides retains the merged view when the retry response is lost', async t => {
    const fresh = revision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide']);
    const editor = await openEditor(t, [revision('v1'), conflict, fresh, () => Promise.reject(new TypeError('Connection lost'))]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();
    editor.save();
    editor.hide();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get, post('v2', change(0, 'Local title'))]);
    assert.deepEqual(editor.values(), ['Local title', 'Remote detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.match(editor.byId('message').textContent, /may have saved your changes/);
});

for (const [label, reply] of [
    ['a lost response', () => Promise.reject(new TypeError('Connection lost'))],
    ['an unusable success response', () => Response.json({ version: 'v2' })],
]) {
    test(`Slides stops after ${label}`, async t => {
        const editor = await openEditor(t, [revision('v1'), reply]);
        editor.edit(0, 'Local title');
        editor.save();
        await setImmediate();
        editor.save();
        editor.hide();
        await setImmediate();

        assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title'))]);
        assert.equal(editor.values()[0], 'Local title');
        assert.equal(editor.byId('save-status').textContent, 'Reload required');
        assert.match(editor.byId('message').textContent, /may have saved your changes/);
    });
}
