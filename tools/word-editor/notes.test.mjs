import assert from 'node:assert/strict';
import { webcrypto } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { closeAfterTest } from './test-assets.mjs';
import { draftIndex } from './editor-draft-index.fixture.mjs';
import { mergeNote } from '../../src/CellBridge.Editors.AspNetCore/Assets/notes-merge.js';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const template = await readFile(new URL('Notes.html', assets), 'utf8');
const script = await readFile(new URL('bundles/notes.js', assets), 'utf8');
const saved = { name: 'Test.md', format: 'markdown', text: '# First', canWrite: true,
    csrfToken: 'test-csrf-token', lifecycleGeneration: '2', revision: '9007199254740993', maxBytes: 262144 };

function response(body, status = 200) {
    return new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json' } });
}

async function until(predicate, message) {
    const expires = Date.now() + 3000;
    while (!predicate() && Date.now() < expires) await delay(10);
    assert.ok(predicate(), message);
}

function setup(t, api = '/api/notes/test', changeFeed = false, { discussions = false, deepLink = '', drafts, disableCrypto } = {}) {
    const html = template.replaceAll('{{assets}}', '/assets').replace('{{apiUrl}}', api)
        .replace('{{enableChangeFeed}}', String(changeFeed))
        .replace('{{discussionUrl}}', discussions ? api + '/discussions' : '')
        .replace('{{libraryUrl}}', '/library');
    const { window } = new JSDOM(html, { url: 'https://notes.example/notes/test' + deepLink, runScripts: 'outside-only' });
    const unexpected = [];
    closeAfterTest(t, window, unexpected);
    window.TextEncoder = TextEncoder;
    window.TextDecoder = TextDecoder;
    if (drafts) {
        window.indexedDB = drafts.index;
        if (!disableCrypto) Object.defineProperty(window, 'crypto', { value: webcrypto });
    }
    window.confirm = () => true;
    window.HTMLDialogElement.prototype.showModal = function () { this.open = true; };
    window.HTMLDialogElement.prototype.close = function () {
        this.open = false;
        window.queueMicrotask(() => this.dispatchEvent(new window.Event('close')));
    };
    const get = id => window.document.getElementById(id);
    const edit = text => {
        get('note-text').value = text;
        get('note-text').dispatchEvent(new window.Event('input'));
    };
    return { window, get, edit, unexpected };
}

async function start(t, initial, reply = () => undefined, options) {
    const { window, get, edit, unexpected } = setup(t, undefined, false, options);
    const requests = [];
    let opening = true;
    Object.defineProperty(window.document, 'hidden', { value: false });
    window.fetch = async (url, options) => {
        const { pathname, search } = new URL(url, window.location.href);
        const path = pathname.replace('/api/notes/test', '') + search;
        if (opening && path === '' && !options.method) {
            opening = false;
            return response(initial);
        }
        const command = options.body ? JSON.parse(options.body) : null;
        requests.push({ path, command, csrf: options.headers['X-CellBridge-CSRF'] });
        const result = await reply(path, command);
        if (result !== undefined) return result;
        unexpected.push({ path, command });
        return response({ error: 'Unexpected request' }, 500);
    };
    window.eval(script);
    await until(() => !get('note-workspace').hidden, 'The note opened');
    return { window, get, edit, requests };
}

const discussionVersion = 'a'.repeat(43);
const discussionThread = 'b884d24a-172c-4c3e-83a8-f51ab1d41e67';
const discussionTime = '2026-12-27T14:00:00+00:00';
const threadMessage = text => ({ author: 'Reader', text, created: discussionTime, mentions: [] });
const inboxView = (notices = []) => ({ unread: notices.filter(notice => !notice.read).length, notices, more: false });

test('a read-only Notes commenter selects source lines, mentions, assigns, replies and opens the inbox', async t => {
    const note = { ...saved, text: '# Heading\r\nbeta\rgamma\ndelta', canWrite: false, discussionVersion };
    const person = { id: 'candidate', name: '<img src=x>' };
    const discussion = { version: 0, canPost: true, canWrite: false, documentVersion: discussionVersion,
        recipients: [person], threads: [] };
    const notice = { id: 'notice', kind: 'mention', updated: discussionTime, document: 'Other.md', read: false,
        url: '/notes/other?discussion=' + discussionThread, api: '/api/notes/other/discussions' };
    const { window, get, requests } = await start(t, note, (path, command) => {
        if (path === '/api/notes/other/discussions' && command.action === 'readNotice') {
            notice.read = true;
            return new Response(null, { status: 204 });
        }
        if (path !== '/discussions') return;
        if (command.action === 'read') return response(discussion);
        if (command.action === 'inbox') return response(inboxView([notice]));
        if (command.action === 'create') {
            discussion.version++;
            discussion.threads.push({ id: discussionThread, anchor: { ...command.anchor, label: 'Lines 2–3',
                version: discussionVersion, revision: note.revision }, assignedTo: person.name, assignee: person.id,
                messages: [threadMessage(command.text)] });
            return response({ thread: discussionThread });
        }
        if (command.action === 'reply') {
            discussion.version++;
            discussion.threads[0].messages.push(threadMessage(command.text));
            return response({ thread: discussionThread });
        }
    }, { discussions: true });
    const source = get('note-text');
    const dialog = get('editor-discussion-dialog');
    const button = label => [...dialog.querySelectorAll('button')].find(item => item.textContent === label);
    assert.ok(source.readOnly);
    assert.ok(get('note-save').hidden);
    assert.ok(get('note-import').hidden);
    assert.equal(get('note-preview').querySelector('h1').textContent, 'Heading');
    source.focus();
    source.setSelectionRange(source.value.indexOf('beta'), source.value.indexOf('delta'));
    get('editor-discussions').click();
    await until(() => button('Start thread'), 'A saved line range can be discussed');
    assert.equal(button('Review'), undefined);
    assert.equal(button('Propose change'), undefined);
    assert.match(dialog.textContent, /Discuss Lines 2–3/u);
    const message = dialog.querySelector('textarea');
    message.value = '<script>literal text</script>';
    dialog.querySelector('input[type="checkbox"]').click();
    const assignee = dialog.querySelector('select');
    assignee.value = person.id;
    assignee.dispatchEvent(new window.Event('change'));
    button('Start thread').click();
    await until(() => button('Post reply'), 'The saved thread can receive replies');
    const create = requests.find(item => item.command?.action === 'create');
    assert.deepEqual(create.command, { action: 'create', text: message.value, mentions: [person.id],
        documentVersion: discussionVersion, anchor: { line: 2, endLine: 3 }, assignee: person.id, version: 0 });
    assert.equal(create.csrf, note.csrfToken);
    assert.equal(dialog.querySelector('script, img'), null);
    dialog.querySelector('textarea').value = 'Follow-up';
    button('Post reply').click();
    await until(() => dialog.textContent.includes('Follow-up'), 'The reply is shown');
    button('Go to location').click();
    assert.equal(source.value.slice(source.selectionStart, source.selectionEnd), 'beta\ngamma');
    assert.ok(!dialog.open);
    get('editor-discussions').click();
    button('Inbox (1)').click();
    await until(() => dialog.querySelector('a[href^="/notes/other"]'), 'The inbox contains a discussion deep link');
    const link = dialog.querySelector('a[href^="/notes/other"]');
    assert.equal(link.getAttribute('href'), notice.url);
    button('Mark as read').click();
    await until(() => button('Inbox'), 'Marking the notice read updated the inbox');
});

test('dirty and stale Notes open the anchored saved text and start new threads only after a save', async t => {
    const note = { ...saved, name: 'Test.txt', format: 'text', text: 'first\nold second', discussionVersion };
    const nextVersion = 'b'.repeat(43);
    const discussion = { version: 1, canPost: true, canWrite: true, documentVersion: nextVersion, recipients: [],
        threads: [{ id: discussionThread, anchor: { revision: note.revision, line: 2, endLine: 2,
            label: 'Line 2', version: discussionVersion }, messages: [threadMessage('Old line')] }] };
    const nextRevision = (BigInt(note.revision) + 1n).toString();
    const { get, edit, requests } = await start(t, note, (path, command) => {
        if (path === '/discussions' && command.action === 'read') return response(discussion);
        if (path === '/discussions' && command.action === 'inbox') return response(inboxView());
        if (path === '/versions') return response({ revision: note.revision, lifecycleGeneration: note.lifecycleGeneration,
            nextOffset: null, items: [{ revision: note.revision, modifiedUtc: discussionTime }] });
        if (path === `/versions/${note.revision}`) return response({ ...note, canWrite: false, csrfToken: null });
        if (path === '' && command) return response({ revision: nextRevision, lifecycleGeneration: note.lifecycleGeneration,
            discussionVersion: nextVersion });
    }, { discussions: true, deepLink: '?discussion=' + discussionThread });
    const dialog = get('editor-discussion-dialog');
    const button = label => [...dialog.querySelectorAll('button')].find(item => item.textContent === label);
    await until(() => button(`Open revision ${note.revision}`), 'The stale deep link offers saved history');
    assert.equal(button('Go to location'), undefined);
    button('Close').click();
    const source = get('note-text');
    edit('new first\nnew second');
    source.focus();
    source.setSelectionRange(11, 11);
    discussion.documentVersion = discussionVersion;
    get('editor-discussions').click();
    await until(() => button(`Open revision ${note.revision}`), 'A dirty editor also offers the saved revision');
    assert.equal(button('New thread'), undefined);
    assert.equal(button('Go to location'), undefined);
    button(`Open revision ${note.revision}`).click();
    await until(() => !get('history-preview-pane').hidden, 'The saved revision opened');
    assert.equal(get('history-location').textContent, 'old second');
    assert.equal(source.value, 'new first\nnew second');
    get('note-save').click();
    await until(() => get('note-status').textContent === 'Saved', 'The edited text saved');
    discussion.documentVersion = nextVersion;
    source.focus();
    get('editor-discussions').click();
    await until(() => button('New thread'), 'A newly saved line can be discussed');
    assert.equal(button('Go to location'), undefined);
    button('New thread').click();
    assert.match(dialog.textContent, /Discuss Line 2/u);
    assert.ok(button('Start thread'));
    assert.equal(requests.filter(item => item.command?.action === 'create').length, 0);
});

test('a denied discussion read hides the saved note and removes discussion controls', async t => {
    let denied = false;
    const note = { ...saved, canWrite: false, discussionVersion };
    const { get } = await start(t, note, (path, command) => {
        if (path !== '/discussions') return;
        if (command.action === 'inbox') return response(inboxView());
        if (command.action === 'read' && denied) return response({ error: 'Access changed.' }, 403);
    }, { discussions: true });
    denied = true;
    get('editor-discussions').click();
    await until(() => get('note-status').dataset.state === 'unavailable', 'Access loss clears saved content');
    assert.ok(get('note-workspace').hidden);
    assert.equal(get('note-text').value, '');
    assert.equal(get('note-preview').textContent, '');
    assert.equal(get('editor-discussions'), null);
    assert.equal(get('editor-discussion-dialog'), null);
});

test('Markdown renders tables and checklists while blocking HTML, unsafe links and all images', async t => {
    const { get } = await start(t, { ...saved, canWrite: false, text: [
        '# Title',
        '',
        '| Name | Value |',
        '| --- | ---: |',
        '| Coffee | 3 |',
        '',
        '- [x] Done',
        '- [ ] Next',
        '',
        '[safe](https://example.test/) [local](/library) [JS](java&#x73;cript:alert(1))',
        '[bad](data:text/html,test) [scheme relative](//example.test/)',
        '![Remote picture](https://example.test/track.gif) ![local picture](/tracking)',
        '<script>alert(1)</script><img src="https://example.test/track" onerror="alert(1)">',
    ].join('\n') });
    const preview = get('note-preview');
    assert.equal(preview.querySelector('h1')?.textContent, 'Title');
    assert.equal(preview.querySelector('td[data-align="right"]')?.textContent, '3');
    assert.deepEqual(Array.from(preview.querySelectorAll('input'), item => [item.checked, item.disabled]), [
        [true, true], [false, true],
    ]);
    assert.deepEqual(Array.from(preview.querySelectorAll('a'), link => [
        link.getAttribute('href'), link.rel, link.target,
    ]), [['https://example.test/', 'noopener noreferrer', '_blank'], ['/library', 'noopener noreferrer', '_blank']]);
    assert.equal(preview.querySelector('script, img, iframe, [onerror]'), null);
    assert.match(preview.textContent, /Remote picture local picture/);
    assert.match(preview.textContent, /<script>alert\(1\)<\/script>/);
    assert.equal(get('note-source').hidden, true);
    assert.equal(get('note-save').hidden, true);
});

test('plain text stays literal, and autosave preserves an existing CRLF line ending', async t => {
    const { get, edit, requests } = await start(t, { ...saved, format: 'text', name: 'Memo.txt', text: 'one\r\ntwo' },
        (_, command) => response({ revision: '9007199254740994', lifecycleGeneration: command.lifecycleGeneration }));
    assert.equal(get('note-preview-pane').hidden, true);
    edit('<b>literal</b>\ntwo');
    assert.equal(get('note-status').textContent, 'Unsaved changes');
    await until(() => requests.length === 1 && get('note-status').textContent === 'Saved', 'Autosave completed');
    assert.equal(requests[0].command.text, '<b>literal</b>\r\ntwo');
    assert.equal(requests[0].command.revision, '9007199254740993');
    assert.equal(requests[0].csrf, saved.csrfToken);

    const readonly = await start(t, { ...saved, format: 'text', canWrite: false, text: '# Text\n<b>literal</b>' });
    assert.equal(readonly.get('note-preview').textContent, '# Text\n<b>literal</b>');
    assert.equal(readonly.get('note-preview').childElementCount, 0);
});

test('a stale save stops autosave and keeps the latest local text available to copy', async t => {
    const { window, get, edit, requests } = await start(t, saved, () => response({ error: 'Stale note' }, 409));
    const copied = [];
    let download;
    let downloadName;
    Object.defineProperty(window.navigator, 'clipboard', { value: { writeText: async text => copied.push(text) } });
    window.URL.createObjectURL = blob => {
        download = blob;
        return 'blob:https://notes.example/test';
    };
    window.URL.revokeObjectURL = () => {};
    window.HTMLAnchorElement.prototype.click = function () { downloadName = this.download; };
    edit('Before the conflict');
    get('note-save').click();
    await until(() => get('note-status').dataset.state === 'conflict', 'Conflict became visible');
    edit('Continued local editing');
    assert.equal(get('note-save').disabled, true);
    assert.equal(get('note-reopen').hidden, false);
    get('note-copy').click();
    await until(() => copied.length === 1, 'Local text copied');
    assert.deepEqual(copied, ['Continued local editing']);
    await delay(1100);
    assert.equal(requests.length, 1);
    assert.equal(get('note-text').value, 'Continued local editing');
    assert.equal(get('note-download').hidden, false);
    get('note-download').click();
    assert.equal(downloadName, 'Test-local.md');
    const text = await new Promise((resolve, reject) => {
        const reader = new window.FileReader();
        reader.onload = () => resolve(reader.result);
        reader.onerror = reject;
        reader.readAsText(download);
    });
    assert.equal(text, 'Continued local editing');
});

test('a quota rejection allows the smaller edit to use a new save command', async t => {
    const { get, edit, requests } = await start(t, saved, (_, command) => command.text === 'short'
        ? response({ revision: nextRevision, lifecycleGeneration: saved.lifecycleGeneration })
        : response({ error: 'The note exceeds the document storage limit.' }, 507));
    edit('larger note');
    get('note-save').click();
    await until(() => get('note-status').dataset.state === 'failed', 'The server rejected the write');
    edit('short');
    get('note-save').click();
    await until(() => requests.length === 2, 'The smaller note was submitted');
    assert.equal(requests[1].command.text, 'short');
    assert.notEqual(requests[0].command.operationId, requests[1].command.operationId);
    await until(() => get('note-status').textContent === 'Saved', 'The smaller edit was saved');
});

test('a failed save keeps edits and retries the same command before saving newer text', async t => {
    let attempts = 0;
    const { window, get, edit, requests } = await start(t, saved, (_, command) => {
        if (++attempts === 1) return response({ error: 'Storage unavailable' }, 503);
        return response({ revision: String(9007199254740992n + BigInt(attempts)), lifecycleGeneration: command.lifecycleGeneration });
    });
    edit('First draft');
    get('note-save').click();
    await until(() => get('note-status').dataset.state === 'failed', 'Save failure became visible');
    assert.match(get('note-status').textContent, /Changes are unsaved.*Storage unavailable/);
    assert.equal(window.dispatchEvent(new window.Event('beforeunload', { cancelable: true })), false);
    edit('Latest draft');
    get('note-save').click();
    await until(() => requests.length === 3 && get('note-status').textContent === 'Saved', 'Both saves completed');
    assert.deepEqual(requests[1].command, requests[0].command);
    assert.equal(requests[2].command.text, 'Latest draft');
    assert.equal(requests[2].command.revision, '9007199254740994');
    assert.notEqual(requests[2].command.operationId, requests[1].command.operationId);
    assert.equal(window.dispatchEvent(new window.Event('beforeunload', { cancelable: true })), true);
});

test('history previews separate content and restores against the current revision', async t => {
    const older = { ...saved, revision: '9007199254740992', text: '# History\n\n- [ ] Historical task', canWrite: false };
    const { get, requests } = await start(t, saved, (path, command) => {
        if (path === '/versions') return response({
            revision: saved.revision, lifecycleGeneration: saved.lifecycleGeneration, nextOffset: null,
            items: [{ revision: older.revision, modifiedUtc: '2026-03-01T10:00:00Z', author: 'Writer' }],
        });
        if (path === '/versions/' + older.revision) return response(older);
        if (path === '/versions/' + older.revision + '/restore')
            return response({ revision: '9007199254740994', lifecycleGeneration: command.lifecycleGeneration });
    });
    get('note-history').open = true;
    await until(() => get('history-versions').childElementCount === 1, 'History loaded');
    get('history-versions').querySelector('button').click();
    await until(() => !get('history-preview-pane').hidden, 'Historical preview loaded');
    assert.equal(get('history-preview').querySelector('h1').textContent, 'History');
    assert.equal(get('history-preview').querySelector('input').disabled, true);
    assert.equal(get('note-text').value, saved.text);
    get('history-restore').click();
    await until(() => get('note-text').value === older.text && get('note-status').textContent === 'Saved', 'Restore completed');
    assert.equal(requests[2].command.revision, saved.revision);
    assert.equal(requests[2].command.lifecycleGeneration, saved.lifecycleGeneration);
    assert.equal(requests[2].command.text, undefined);
});

const apiPath = '/app/teams/demo/api/notes/test';
const syncPath = '/app/teams/demo/api/documents/test/changes';
const nextRevision = '9007199254740994';
const laterRevision = '9007199254740995';
const nextNote = { ...saved, revision: nextRevision, text: '# From another tab' };
const change = revision => ({ kind: 'saved', revision, createdUtc: '2026-03-01T10:00:00Z' });
const feed = (cursor, changes = [], hasMore = false) => ({ cursor, changes, hasMore, resetRequired: false });

function startSync(t, hidden = false, options) {
    const { window, get, edit } = setup(t, apiPath, true, options);
    const requests = [];
    const timers = new Map();
    let timerId = 0;
    Object.defineProperty(window.document, 'hidden', { get: () => hidden });
    window.setTimeout = (callback, duration) => {
        timers.set(++timerId, { callback, duration });
        return timerId;
    };
    window.clearTimeout = id => timers.delete(id);
    window.fetch = (input, options) => new Promise(resolve => {
        const url = new URL(input, window.location.href);
        const reply = (body, status) => resolve(response(body, status));
        requests.push({ url, options, reply });
    });
    t.after(() => assert.deepEqual(requests.map(({ url }) => url.href), []));
    window.eval(script);

    async function scheduled(duration) {
        const nextTimer = () => [...timers].find(([, timer]) => timer.duration === duration);
        await until(nextTimer, `Scheduled a ${duration} ms timer`);
        return nextTimer();
    }

    return {
        get, edit, window, requests, timers, scheduled,
        setHidden(value) {
            hidden = value;
            window.document.dispatchEvent(new window.Event('visibilitychange'));
        },
        async next(path, { method = 'GET', cursor = null } = {}) {
            await until(() => requests.length > 0, `Requested ${path}`);
            const { url, options, reply } = requests.shift();
            assert.equal(url.origin, 'https://notes.example');
            assert.equal(url.pathname, path);
            assert.equal(url.searchParams.get('cursor'), cursor);
            assert.equal(options.method ?? 'GET', method);
            assert.equal(options.mode, 'same-origin');
            assert.equal(options.credentials, 'same-origin');
            if (method === 'GET') {
                assert.equal(options.cache, 'no-store');
                assert.equal(options.headers['X-CellBridge-CSRF'], undefined);
            }
            return { reply, command: options.body && JSON.parse(options.body), options };
        },
        async tick(duration) {
            const [id, timer] = await scheduled(duration);
            timers.delete(id);
            timer.callback();
        },
    };
}

async function openSync(client, view = saved) {
    (await client.next(syncPath)).reply(feed('baseline+/%?'));
    (await client.next(apiPath)).reply(view);
    await client.tick(0);
    return client.next(syncPath, { cursor: 'baseline+/%?' });
}

const draftNote = { ...saved, draftScope: 'n'.repeat(43), text: 'first\r\nsecond' };
const editedNote = 'local first\nsecond';

function draftFixture() {
    const { index, records } = draftIndex();
    const expiresAt = Date.now() + 60 * 60 * 1000;
    const key = Buffer.from(webcrypto.getRandomValues(new Uint8Array(32))).toString('base64url');
    const envelope = 'opaque-test-envelope';
    const result = { key, envelope, expiresAt };
    return {
        index, records, result,
        reply(command, version = draftNote.revision) {
            assert.equal(command.scope, draftNote.draftScope);
            assert.ok(command.envelope === undefined || command.envelope === envelope);
            return response({ ...result, version });
        },
    };
}

function openDrafts({ window, get }) {
    window.document.querySelector('.editor-draft-button').click();
    const dialog = get('editor-stored-drafts');
    return selector => dialog.querySelector(selector);
}

async function startWithDrafts(t, drafts, save) {
    const client = await start(t, draftNote, (path, command) => {
        if (path === '/draft-key') return drafts.reply(command);
        if (path === '' && command) return save?.(command);
    }, { drafts });
    const query = openDrafts(client);
    query('[data-opt-in]').click();
    await until(() => query('[data-storage-status]').textContent.includes(' is on '), 'Draft storage was enabled');
    client.get('editor-stored-drafts').close();
    client.edit(editedNote);
    await until(() => drafts.records.size === 1, 'The edit was checkpointed');
    return client;
}

async function checkpoint(t, drafts) {
    const client = await startWithDrafts(t, drafts);
    assert.deepEqual(client.requests.map(({ path }) => path), ['/draft-key']);
    assert.equal(client.window.localStorage.length, 0);
    assert.equal(client.window.sessionStorage.length, 0);
    const [record] = drafts.records.values();
    assert.ok(record.ciphertext.byteLength > 16);
    assert.equal(Buffer.from(record.ciphertext).includes('local first'), false);
    assert.equal(JSON.stringify(record).includes(draftNote.csrfToken), false);
    client.window.close();
}

async function reviewDraft(client) {
    const query = openDrafts(client);
    await until(() => query('select').options.length === 1, 'The encrypted draft was listed');
    query('[data-review]').click();
    await until(() => query('textarea').value === editedNote, 'The draft was decrypted for review');
    return query;
}

test('a confirmed autosave clears the active encrypted checkpoint', async t => {
    const drafts = draftFixture();
    const client = await startWithDrafts(t, drafts, () =>
        response({ revision: nextRevision, lifecycleGeneration: draftNote.lifecycleGeneration }));
    await until(() => client.get('note-status').textContent === 'Saved', 'Autosave succeeded');
    await until(() => drafts.records.size === 0, 'Autosave removed the checkpoint');
});

test('Notes recovers with renewed credentials, holds autosave and removes the draft only after a confirmed save', async t => {
    const drafts = draftFixture();
    await checkpoint(t, drafts);
    const renewed = { ...draftNote, csrfToken: 'renewed-note-token' };
    let attempts = 0;
    const client = await start(t, renewed, (path, command) => {
        if (path === '/draft-key') return drafts.reply(command);
        if (path === '' && command) return ++attempts === 1 ? response({ error: 'Unavailable' }, 503)
            : response({ revision: nextRevision, lifecycleGeneration: renewed.lifecycleGeneration });
    }, { drafts });
    const { get, requests } = client;
    assert.equal(get('note-text').value, 'first\nsecond');
    assert.deepEqual(requests, []);
    const query = await reviewDraft(client);
    assert.equal(query('[data-opt-in]').checked, false);
    assert.equal(get('note-text').value, 'first\nsecond');
    assert.equal(requests[0].csrf, renewed.csrfToken);
    query('[data-restore]').click();
    await until(() => get('note-text').value === editedNote, 'Recovered text is in the editor');
    await delay(1100);
    assert.deepEqual(requests.map(({ path }) => path), ['/draft-key', '/draft-key']);
    assert.equal(drafts.records.size, 1);
    get('note-save').click();
    await until(() => get('note-save').textContent === 'Retry save', 'The unconfirmed save can be retried');
    assert.equal(drafts.records.size, 1);
    get('note-save').click();
    await until(() => drafts.records.size === 0, 'Confirmed save removed the checkpoint');
    assert.equal(get('note-status').textContent, 'Saved');
    const [, , first, retry] = requests;
    assert.deepEqual(first, retry);
    assert.equal(first.command.text, 'local first\r\nsecond');
    assert.equal(first.command.revision, renewed.revision);
    assert.equal(first.command.lifecycleGeneration, renewed.lifecycleGeneration);
});

test('Notes recovers a stale draft against its original revision and saves only the applied merge', async t => {
    const drafts = draftFixture();
    await checkpoint(t, drafts);
    const head = { ...draftNote, text: 'first\r\nremote second', revision: nextRevision };
    const client = await start(t, head, (path, command) => {
        if (path === '/draft-key') return drafts.reply(command, head.revision);
        if (path === '/versions/' + draftNote.revision) return response({ ...draftNote, canWrite: false });
        if (path === '' && !command) return response(head);
        if (path === '' && command) return response({ revision: laterRevision, lifecycleGeneration: head.lifecycleGeneration });
    }, { drafts });
    const { get, requests } = client;
    const query = await reviewDraft(client);
    assert.match(query('[data-review-status]').textContent, /saved revision changed/);
    query('[data-restore]').click();
    await until(() => get('note-text').value === editedNote, 'The old draft opened for a merge');
    assert.equal(get('note-save').disabled, true);
    assert.equal(drafts.records.size, 1);
    get('note-review').click();
    await until(() => !get('note-apply').disabled, 'The two disjoint edits could be merged');
    assert.match(get('note-comparison-results').textContent, /local first\nremote second/);
    get('note-apply').click();
    await until(() => get('note-text').value === 'local first\nremote second', 'The reviewed merge was applied');
    assert.equal(requests.some(({ path, command }) => path === '' && command), false);
    get('note-save').click();
    await until(() => drafts.records.size === 0, 'The saved merge cleared the checkpoint');
    assert.equal(requests.at(-1).command.revision, head.revision);
    assert.equal(requests.at(-1).command.text, 'local first\r\nremote second');
});

test('Notes preserves live edits and offers export when the original revision is unavailable', async t => {
    const drafts = draftFixture();
    await checkpoint(t, drafts);
    const head = { ...draftNote, text: 'Current head', revision: nextRevision };
    const client = await start(t, head, (path, command) => {
        if (path === '/draft-key') return drafts.reply(command, head.revision);
        if (path === '/versions/' + draftNote.revision) return response({}, 404);
    }, { drafts });
    const { get, edit, requests } = client;
    const query = await reviewDraft(client);
    edit('Edit in this tab');
    query('[data-restore]').click();
    await until(() => query('[data-restore]').disabled, 'Recovery rechecked that the editor is clean');
    assert.equal(get('note-text').value, 'Edit in this tab');
    assert.equal(requests.some(({ path }) => path.startsWith('/versions')), false);
    edit(head.text);
    query('[data-review]').click();
    await until(() => !query('[data-restore]').disabled, 'A clean editor can try recovery');
    query('[data-restore]').click();
    await until(() => query('[data-review-status]').textContent.includes('original revision is unavailable'),
        'The missing original revision was reported');
    assert.equal(query('[data-export]').hidden, false);
    assert.equal(get('note-text').value, head.text);
    assert.equal(drafts.records.size, 1);
});

test('Notes keeps the recovered text when the shared feed reports a newer saved revision', async t => {
    const drafts = draftFixture();
    await checkpoint(t, drafts);
    const client = startSync(t, false, { drafts });
    const poll = await openSync(client, draftNote);
    const query = openDrafts(client);
    await until(() => query('select').options.length === 1, 'The encrypted draft was listed');
    const keyPath = apiPath + '/draft-key';
    const release = { ...drafts.result, version: draftNote.revision };
    query('[data-review]').click();
    (await client.next(keyPath, { method: 'POST' })).reply(release);
    await until(() => !query('[data-restore]').hidden, 'The draft could be recovered');
    query('[data-restore]').click();
    (await client.next(keyPath, { method: 'POST' })).reply(release);
    await until(() => client.get('note-text').value === editedNote, 'The draft was recovered');
    poll.reply(feed('new-head', [change(nextRevision)]));
    await client.scheduled(5000);
    assert.equal(client.get('note-text').value, editedNote);
    assert.equal(client.get('note-save').disabled, true);
    assert.equal(client.get('note-review').hidden, false);
    assert.equal(client.requests.length, 0);
    assert.equal(drafts.records.size, 1);
});

test('Notes hides draft recovery without write access or Web Crypto and rechecks access before export or discard', async t => {
    const drafts = draftFixture();
    await checkpoint(t, drafts);
    for (const [view, disableCrypto] of [[{ ...draftNote, canWrite: false }, false], [draftNote, true]]) {
        const client = await start(t, view, undefined, { drafts, disableCrypto });
        assert.equal(client.get('editor-stored-drafts'), null);
        assert.deepEqual(client.requests, []);
    }
    let status = 200;
    const client = await start(t, draftNote, (path, command) => {
        if (path === '/draft-key') return status === 200 ? drafts.reply(command) : response({}, status);
    }, { drafts });
    const { window } = client;
    const exported = [];
    window.Blob = Blob;
    window.URL.createObjectURL = blob => { exported.push(blob); return 'blob:note-draft'; };
    window.URL.revokeObjectURL = () => {};
    window.HTMLAnchorElement.prototype.click = () => {};
    const query = await reviewDraft(client);
    status = 403;
    query('[data-export]').click();
    await until(() => query('[data-review-status]').textContent.includes('same account'), 'Revocation was checked again');
    assert.equal(query('textarea').value, '');
    assert.deepEqual(exported, []);
    status = 409;
    query('[data-review]').click();
    await until(() => query('[data-review-status]').textContent.includes('same account'), 'The stale scope was refused');
    assert.equal(query('textarea').value, '');
    status = 200;
    query('[data-review]').click();
    await until(() => query('textarea').value === editedNote, 'The draft was reviewed under the original scope');
    query('[data-export]').click();
    await until(() => exported.length === 1, 'Export was explicitly requested');
    assert.equal(await exported[0].text(), 'local first\r\nsecond');
    query('[data-discard]').click();
    await until(() => drafts.records.size === 0, 'The selected draft was discarded');
    assert.equal(client.get('note-text').value, 'first\nsecond');
});

test('a baseline precedes the note read and the client drains pages before adopting a fresh head', async t => {
    const client = startSync(t);
    (await openSync(client)).reply(feed('second', [change(nextRevision)], true));
    await client.tick(0);
    (await client.next(syncPath, { cursor: 'second' })).reply(feed('third', [change(laterRevision)]));
    const updated = { ...nextNote, name: 'Renamed.txt', format: 'text', revision: laterRevision, csrfToken: 'updated-csrf-token' };
    (await client.next(apiPath)).reply(updated);
    await until(() => client.get('note-name').textContent === updated.name, 'The page adopted the new metadata');
    assert.equal(client.get('note-text').value, updated.text);
    assert.equal(client.get('note-preview-pane').hidden, true);
    assert.equal(client.get('note-sync-status').hidden, true);
    await client.tick(5000);
    (await client.next(syncPath, { cursor: 'third' })).reply(feed('idle'));
    client.edit('After the refresh');
    client.get('note-save').click();
    const write = await client.next(apiPath, { method: 'POST' });
    assert.equal(write.command.revision, laterRevision);
    assert.equal(write.options.headers['X-CellBridge-CSRF'], updated.csrfToken);
    write.reply({ revision: '9007199254740996', lifecycleGeneration: saved.lifecycleGeneration });
    await until(() => client.get('note-status').textContent === 'Saved', 'The refreshed note was saved');
});

test('a draft created during a refresh is kept, with copy and reopen actions', async t => {
    const client = startSync(t);
    (await openSync(client)).reply(feed('changed', [change(nextRevision)]));
    const refresh = await client.next(apiPath);
    client.edit('Draft typed during the read');
    refresh.reply(nextNote);
    await client.tick(5000);
    (await client.next(syncPath, { cursor: 'changed' })).reply(feed('idle'));
    await client.scheduled(5000);
    assert.equal(client.get('note-text').value, 'Draft typed during the read');
    assert.equal(client.get('note-status').dataset.state, 'dirty');
    assert.match(client.get('note-sync-status').textContent, /out of date.*Review saved changes/);
    assert.equal(client.get('note-save').disabled, true);
    assert.equal(client.get('note-copy').hidden, false);
    assert.equal(client.get('note-reopen').hidden, false);
    assert.equal([...client.timers.values()].some(timer => timer.duration === 1000), false);
});

test('permission invalidation updates the clean read-only view and removal hides saved content', async t => {
    const client = startSync(t);
    (await openSync(client)).reply(feed('invalidated', [{ kind: 'invalidated', revision: null }]));
    (await client.next(apiPath)).reply({ ...saved, canWrite: false, csrfToken: null });
    await until(() => client.get('note-status').textContent === 'Read only', 'Write access was removed');
    assert.equal(client.get('note-source').hidden, true);
    assert.equal(client.get('note-save').hidden, true);
    await client.tick(5000);
    (await client.next(syncPath, { cursor: 'invalidated' })).reply({}, 404);
    await until(() => client.get('note-status').dataset.state === 'unavailable', 'Read access was removed');
    assert.equal(client.get('note-workspace').hidden, true);
    assert.equal(client.get('note-history').hidden, true);
    assert.equal(client.get('note-preview').textContent, '');
    assert.equal(client.get('note-text').value, '');
    assert.equal(client.get('note-reopen').hidden, false);
    assert.equal(client.timers.size, 0);
});

test('a refresh waits while a text composition is active, even before the textarea changes', async t => {
    const client = startSync(t);
    (await openSync(client)).reply(feed('changed', [change(nextRevision)]));
    const refresh = await client.next(apiPath);
    client.get('note-text').dispatchEvent(new client.window.CompositionEvent('compositionstart'));
    refresh.reply(nextNote);
    await client.tick(5000);
    (await client.next(syncPath, { cursor: 'changed' })).reply(feed('idle'));
    await client.scheduled(5000);
    assert.equal(client.get('note-text').value, saved.text);
    client.get('note-text').dispatchEvent(new client.window.CompositionEvent('compositionend'));
    await client.tick(5000);
    (await client.next(syncPath, { cursor: 'idle' })).reply(feed('ready'));
    (await client.next(apiPath)).reply(nextNote);
    await until(() => client.get('note-text').value === nextNote.text, 'The note refreshed after composition');
});

test('opening history during refresh leaves the current note alone until history closes', async t => {
    const client = startSync(t);
    (await openSync(client)).reply(feed('changed', [change(nextRevision)]));
    const refresh = await client.next(apiPath);
    client.get('note-history').open = true;
    (await client.next(apiPath + '/versions')).reply({
        revision: saved.revision, lifecycleGeneration: saved.lifecycleGeneration, nextOffset: null,
        items: [{ revision: saved.revision, modifiedUtc: '2026-03-01T10:00:00Z' }],
    });
    refresh.reply(nextNote);
    await client.scheduled(5000);
    assert.equal(client.get('note-text').value, saved.text);
    assert.match(client.get('note-sync-status').textContent, /Close version history/);
    assert.equal(client.get('history-versions').childElementCount, 1);
    client.get('note-history').open = false;
    await client.tick(0);
    (await client.next(syncPath, { cursor: 'changed' })).reply(feed('ready'));
    (await client.next(apiPath)).reply(nextNote);
    await until(() => client.get('note-text').value === nextNote.text, 'The note refreshed after closing history');
    assert.equal(client.get('history-versions').childElementCount, 0);
});

test('revocation while writing retains the draft and ignores the late write result', async t => {
    const client = startSync(t);
    const check = await openSync(client);
    client.edit('Keep this local draft');
    client.get('note-save').click();
    const write = await client.next(apiPath, { method: 'POST' });
    check.reply({}, 401);
    await until(() => client.get('note-status').dataset.state === 'unavailable', 'Revocation became visible');
    write.reply({ revision: nextRevision, lifecycleGeneration: saved.lifecycleGeneration });
    await until(() => !client.get('note-reopen').disabled, 'The write finished');
    assert.equal(client.get('note-text').value, 'Keep this local draft');
    assert.equal(client.get('note-text').readOnly, true);
    assert.equal(client.get('note-copy').hidden, false);
    assert.equal(client.get('note-preview').textContent, '');
    assert.equal(client.get('note-status').dataset.state, 'unavailable');
    assert.equal(client.window.dispatchEvent(new client.window.Event('beforeunload', { cancelable: true })), false);
});

test('a feed event during an ambiguous save still allows retrying the same operation', async t => {
    const client = startSync(t);
    const check = await openSync(client);
    client.edit('First draft');
    client.get('note-save').click();
    const first = await client.next(apiPath, { method: 'POST' });
    check.reply(feed('saved', [change(nextRevision)]));
    await client.scheduled(5000);
    assert.equal(client.get('note-status').dataset.state, 'saving');
    assert.equal(client.get('note-sync-status').hidden, true);
    first.reply({ error: 'Response unavailable' }, 503);
    await until(() => client.get('note-status').dataset.state === 'failed', 'The save outcome is unknown');
    assert.match(client.get('note-sync-status').textContent, /Retry the pending change/);
    assert.equal(client.get('note-review').hidden, true);
    client.edit('Newer draft');
    client.get('note-save').click();
    const retry = await client.next(apiPath, { method: 'POST' });
    assert.deepEqual(retry.command, first.command);
    retry.reply({ revision: nextRevision, lifecycleGeneration: saved.lifecycleGeneration });
    await until(() => client.get('note-status').dataset.state === 'dirty', 'The first write was confirmed');
    assert.equal(client.get('note-sync-status').hidden, true);
    assert.equal(client.get('note-text').value, 'Newer draft');
    client.get('note-save').click();
    const latest = await client.next(apiPath, { method: 'POST' });
    assert.equal(latest.command.revision, nextRevision);
    assert.equal(latest.command.text, 'Newer draft');
    latest.reply({ revision: laterRevision, lifecycleGeneration: saved.lifecycleGeneration });
    await until(() => client.get('note-status').textContent === 'Saved', 'The newer draft was saved');
});

test('a feed event during a failed restore keeps the selected revision and its retry command', async t => {
    const older = { ...saved, revision: '9007199254740992', text: '# History', canWrite: false };
    const client = startSync(t);
    const check = await openSync(client);
    client.get('note-history').open = true;
    (await client.next(apiPath + '/versions')).reply({
        revision: saved.revision, lifecycleGeneration: saved.lifecycleGeneration, nextOffset: null,
        items: [{ revision: older.revision, modifiedUtc: '2026-03-01T10:00:00Z' }],
    });
    await until(() => client.get('history-versions').childElementCount === 1, 'History opened');
    client.get('history-versions').querySelector('button').click();
    (await client.next(apiPath + '/versions/' + older.revision)).reply(older);
    await until(() => !client.get('history-preview-pane').hidden, 'The revision opened');
    client.get('history-restore').click();
    const path = apiPath + '/versions/' + older.revision + '/restore';
    const restore = await client.next(path, { method: 'POST' });
    restore.reply({ error: 'Response unavailable' }, 503);
    check.reply(feed('restored', [change(nextRevision)]));
    await until(() => client.get('history-restore').textContent === 'Retry restore' &&
        !client.get('note-sync-status').hidden, 'The pending restore remained retryable');
    assert.equal(client.get('note-text').value, saved.text);
    assert.equal(client.get('note-text').readOnly, true);
    assert.equal(client.get('history-preview').querySelector('h1')?.textContent, 'History');
    assert.equal(client.get('history-refresh').disabled, true);
    client.get('history-restore').click();
    const retry = await client.next(path, { method: 'POST' });
    assert.deepEqual(retry.command, restore.command);
    retry.reply({ revision: nextRevision, lifecycleGeneration: saved.lifecycleGeneration });
    await until(() => client.get('note-status').textContent === 'Saved', 'Retry confirmed the restore');
    assert.equal(client.get('note-text').value, older.text);
    assert.equal(client.get('note-sync-status').hidden, true);
});

test('an expired or reset cursor is replaced before refreshing the note', async t => {
    const client = startSync(t);
    (await openSync(client)).reply({}, 400);
    await client.tick(0);
    (await client.next(syncPath)).reply(feed('replaced'));
    (await client.next(apiPath)).reply(nextNote);
    await client.tick(5000);
    (await client.next(syncPath, { cursor: 'replaced' })).reply({ ...feed(null), resetRequired: true });
    await client.tick(0);
    (await client.next(syncPath)).reply(feed('new-lifecycle'));
    (await client.next(apiPath)).reply({ ...saved, lifecycleGeneration: '3', revision: '1', text: '# Recreated' });
    await until(() => client.get('note-text').value === '# Recreated', 'The new lifecycle opened');
    await client.tick(5000);
    (await client.next(syncPath, { cursor: 'new-lifecycle' })).reply(feed('idle'));
    await client.scheduled(5000);
});

test('a stale note read backs off and retries without rolling the view backward or dropping the change', async t => {
    const client = startSync(t);
    (await openSync(client)).reply(feed('changed', [change(laterRevision)]));
    (await client.next(apiPath)).reply(nextNote);
    await until(() => /Retrying/.test(client.get('note-sync-status').textContent), 'The stale response was rejected');
    assert.equal(client.get('note-text').value, saved.text);
    await client.tick(10000);
    (await client.next(syncPath, { cursor: 'changed' })).reply(feed('idle'));
    (await client.next(apiPath)).reply({ ...nextNote, revision: laterRevision });
    await until(() => client.get('note-text').value === nextNote.text, 'The note caught up');
    assert.equal(client.get('note-sync-status').hidden, true);
});

test('a hidden tab pauses polling and discards a late response from an aborted check', async t => {
    const client = startSync(t, true);
    assert.equal(client.requests.length, 0);
    client.setHidden(false);
    await client.tick(0);
    const check = await openSync(client);
    client.setHidden(true);
    assert.equal(check.options.signal.aborted, true);
    check.reply(feed('hidden', [change(nextRevision)]));
    await delay(20);
    assert.equal(client.requests.length, 0);
    assert.equal(client.timers.size, 0);
    assert.equal(client.get('note-text').value, saved.text);
    client.setHidden(false);
    await client.tick(0);
    (await client.next(syncPath, { cursor: 'baseline+/%?' })).reply(feed('visible', [change(nextRevision)]));
    (await client.next(apiPath)).reply(nextNote);
    await until(() => client.get('note-text').value === nextNote.text, 'Visible polling resumed');
});

test('an unavailable feed backs off before opening the note', async t => {
    const client = startSync(t);
    (await client.next(syncPath)).reply({}, 503);
    await client.scheduled(10000);
    assert.equal(client.get('note-workspace').hidden, true);
    assert.match(client.get('note-sync-status').textContent, /Retrying/);
    await client.tick(10000);
    (await openSync(client)).reply(feed('ready'));
    await client.scheduled(5000);
    assert.equal(client.get('note-text').value, saved.text);
    assert.equal(client.get('note-sync-status').hidden, true);
});

test('three-way recovery combines disjoint line edits and detects overlapping replacements and insertions', () => {
    assert.deepEqual(mergeNote('A\nB\nC\nD\nE', 'A\nlocal\nC\nD\nend', 'start\nA\nB\nC\nremote\nE'), {
        text: 'start\nA\nlocal\nC\nremote\nend',
    });
    assert.deepEqual(mergeNote('A\nB\nC\n', 'A\nL\nC\n', 'A\nR\nC\n'), {
        conflicts: [{ start: 1, end: 2, base: 'B\n', local: 'L\n', saved: 'R\n' }],
    });
    assert.deepEqual(mergeNote('A\nB\n', 'A\nnew\nB\n', 'A\nother\nB\n'), {
        conflicts: [{ start: 1, end: 1, base: '', local: 'new\n', saved: 'other\n' }],
    });
    assert.deepEqual(mergeNote('A\nA\nB\nC\n', 'A\nB\nC\nlocal\n', 'A\nB\nremote\n'), {
        text: 'A\nB\nremote\nlocal\n',
    });
    assert.deepEqual(mergeNote('A\nB\nC\n', 'A\nB\ninserted\nC\n', 'A\nC\n'), { text: 'A\ninserted\nC\n' });
    assert.deepEqual(mergeNote('A\nB\nC\n', 'A\nC\n', 'A\nX\nB\nC\n'), { text: 'A\nX\nC\n' });
    assert.deepEqual(mergeNote('A\nB\nC\nD\nE\n', 'A\nlocal\nD\nE\n', 'A\nB\nremote\nE\n'), {
        conflicts: [{ start: 1, end: 4, base: 'B\nC\nD\n', local: 'local\nD\n', saved: 'B\nremote\n' }],
    });
    assert.deepEqual(mergeNote('A\n'.repeat(800), 'B\n'.repeat(800), 'C\n'.repeat(800)), { tooComplex: true });
});

test('reviewing and applying a merge leaves it unsaved until explicitly saved against the fresh head', async t => {
    const original = { ...saved, text: 'Original\nKeep\nClosing' };
    const fresh = { ...original, revision: nextRevision, text: 'Original\r\nKeep\r\nNew closing', csrfToken: 'fresh' };
    const { get, edit, requests } = await start(t, original, (_, command) => {
        if (!command) return response(fresh);
        if (command.revision === saved.revision) return response({ error: 'Stale note' }, 409);
        return response({ revision: laterRevision, lifecycleGeneration: saved.lifecycleGeneration });
    });
    edit('My opening\nKeep\nClosing');
    get('note-save').click();
    await until(() => !get('note-review').hidden, 'Stale note can be reviewed');
    get('note-review').click();
    await until(() => !get('note-apply').hidden, 'Merged text can be applied');
    assert.equal(get('note-comparison-results').querySelector('pre').textContent, 'My opening\nKeep\nNew closing');
    assert.equal(get('note-text').value, 'My opening\nKeep\nClosing');
    assert.equal(requests.filter(item => item.command).length, 1);
    get('note-apply').click();
    await until(() => get('note-comparison').hidden, 'Merge applied to the editor');
    assert.equal(get('note-text').value, 'My opening\nKeep\nNew closing');
    await delay(1100);
    assert.equal(requests.filter(item => item.command).length, 1);
    get('note-save').click();
    await until(() => get('note-status').textContent === 'Saved', 'Merged note saved');
    assert.equal(requests.length, 4);
    assert.equal(requests[3].command.revision, nextRevision);
    assert.equal(requests[3].command.text, 'My opening\r\nKeep\r\nNew closing');
    assert.equal(requests[3].csrf, 'fresh');
});

test('apply rechecks authorization and the saved revision before touching the draft', async t => {
    const original = { ...saved, text: 'A\nB\nC\n' };
    let remote = { ...original, revision: nextRevision, text: 'A\nB\nSaved\n' };
    const { get, edit, requests } = await start(t, original, (_, command) => command
        ? response({ error: 'Stale note' }, 409)
        : remote ? response(remote) : response({}, 403));
    edit('Local\nB\nC\n');
    get('note-save').click();
    await until(() => !get('note-review').hidden, 'Stale note can be reviewed');
    get('note-review').click();
    await until(() => !get('note-apply').hidden, 'First merge is ready');
    remote = { ...remote, revision: laterRevision, text: '<img src="https://example.test/track">\nB\nSaved\n' };
    get('note-apply').click();
    await until(() => /overlaps/.test(get('note-comparison-status').textContent), 'The newer overlap is displayed');
    assert.deepEqual([...get('note-comparison-results').querySelectorAll('.note-conflict pre')].map(pre => pre.textContent),
        ['A\n', 'Local\n', '<img src="https://example.test/track">\n']);
    assert.equal(get('note-comparison-results').querySelector('img'), null);
    assert.equal(get('note-apply').hidden, true);
    assert.equal(get('note-text').value, 'Local\nB\nC\n');
    edit('New local\nB\nC\n');
    assert.equal(get('note-comparison-results').textContent, '');
    remote = null;
    get('note-review').click();
    await until(() => get('note-status').dataset.state === 'unavailable', 'Access loss is displayed');
    assert.equal(get('note-comparison').hidden, true);
    assert.equal(get('note-download-saved').hidden, true);
    assert.equal(get('note-download').hidden, false);
    assert.equal(get('note-text').value, 'New local\nB\nC\n');
    assert.equal(requests.filter(item => item.command).length, 1);
});

test('a change-feed recovery preserves the draft when the note has been replaced or write access removed', async t => {
    const client = startSync(t);
    const check = await openSync(client);
    client.edit('Draft remains');
    check.reply(feed('invalidated', [{ kind: 'invalidated', revision: null }]));
    await until(() => !client.get('note-review').hidden, 'Metadata invalidation enables review');
    client.get('note-review').click();
    (await client.next(apiPath)).reply({ ...saved, canWrite: false, csrfToken: null });
    await until(() => /read access only/.test(client.get('note-comparison-status').textContent), 'Read-only review');
    assert.equal(client.get('note-apply').hidden, true);
    client.get('note-review').click();
    (await client.next(apiPath)).reply({ ...nextNote, lifecycleGeneration: '3', revision: '1' });
    await until(() => /replaced/.test(client.get('note-comparison-status').textContent), 'Replacement review');
    assert.equal(client.get('note-apply').hidden, true);
    assert.equal(client.get('note-text').value, 'Draft remains');
});

test('checklists toggle the exact nested or duplicate source marker while Markdown lookalikes stay literal', async t => {
    const text = '\uFEFF- [ ] Same\r\n  - [ ] Same\r\n\r\n> 2. [X] Same\r\n\r\n' +
        '- [ ] Literal [ ] and `- [ ] code`\r\n\r\n```md\r\n- [ ] Code\r\n```\r\n\r\n' +
        '<script>\r\n- [ ] Raw HTML\r\n</script>\r\n\r\n> -\t[ ] With tab\r\n';
    const { get, edit, requests } = await start(t, { ...saved, text }, (_, command) =>
        response({ revision: nextRevision, lifecycleGeneration: command.lifecycleGeneration }));
    const checkboxes = () => [...get('note-preview').querySelectorAll('input')];
    assert.equal(checkboxes().length, 5);
    assert.ok(checkboxes().every(input => !input.disabled && input.labels[0].textContent.trim()));
    assert.equal(get('note-preview').querySelector('script'), null);
    const original = text.replaceAll('\r\n', '\n');
    checkboxes()[1].focus();
    checkboxes()[1].click();
    assert.equal(get('note-text').value, original.replace('  - [ ] Same', '  - [x] Same'));
    assert.equal(checkboxes()[1].ownerDocument.activeElement, checkboxes()[1]);
    checkboxes()[2].click();
    checkboxes()[4].click();
    const expected = original.replace('  - [ ] Same', '  - [x] Same')
        .replace('2. [X]', '2. [ ]').replace('-\t[ ]', '-\t[x]');
    assert.equal(get('note-text').value, expected);

    const stale = checkboxes()[0];
    edit('New first line\n' + expected);
    assert.equal(stale.disabled, true);
    stale.click();
    assert.equal(get('note-text').value, 'New first line\n' + expected);
    get('note-save').click();
    await until(() => get('note-status').textContent === 'Saved', 'Checkbox edits saved');
    assert.equal(requests[0].command.text, ('New first line\n' + expected).replaceAll('\n', '\r\n'));
});

test('downloading saved text reads the current revision for a reader and preserves its file format and bytes', async t => {
    const current = { ...nextNote, canWrite: false, name: 'Memo.txt', format: 'text', text: '\uFEFFone\r\ntwo' };
    const { window, get, requests } = await start(t, { ...saved, canWrite: false }, () => response(current));
    window.Blob = Blob;
    let download;
    let name;
    window.URL.createObjectURL = blob => {
        download = blob;
        return 'blob:https://notes.example/test';
    };
    window.URL.revokeObjectURL = () => {};
    window.HTMLAnchorElement.prototype.click = function () { name = this.download; };
    assert.equal(get('note-import').hidden, true);
    assert.equal(get('note-download-saved').hidden, false);
    get('note-download-saved').click();
    await until(() => download, 'Saved note downloaded');
    assert.equal(requests.length, 1);
    assert.equal(name, 'Memo.txt');
    assert.equal(download.type, 'text/plain;charset=utf-8');
    assert.deepEqual(Buffer.from(await download.arrayBuffer()), Buffer.from(current.text));
});

test('import validates the file and UTF-8 bytes before confirming replacement of the current draft', async t => {
    const { window, get, edit, requests } = await start(t, { ...saved, text: 'Original\r\nText', maxBytes: 32 },
        (_, command) => response({ revision: nextRevision, lifecycleGeneration: command.lifecycleGeneration }));
    const prompts = [];
    let allow = false;
    window.confirm = prompt => {
        prompts.push(prompt);
        return allow;
    };
    const input = get('note-import-file');
    let file;
    Object.defineProperty(input, 'files', { get: () => [file] });
    async function importFile(name, bytes, message, type = '') {
        file = { name, size: bytes.length, type, arrayBuffer: async () => Uint8Array.from(bytes).buffer };
        input.dispatchEvent(new window.Event('change'));
        await until(() => message.test(get('note-file-status').textContent), 'Expected import result');
    }

    edit('My existing draft');
    await importFile('note.png', Buffer.from('Text'), /Choose a Markdown/);
    await importFile('note.txt', Buffer.from('Text'), /Choose a Markdown/, 'image/png');
    await importFile('note.txt', [0xff], /encoded as UTF-8/);
    await importFile('note.md', [0x00], /control characters/);
    await importFile('note.md', Buffer.alloc(33, 97), /file exceeds/);
    await importFile('note.md', Buffer.from('x\n'.repeat(16)), /this note’s line endings/);
    assert.deepEqual(prompts, []);
    await importFile('new.txt', Buffer.from('\uFEFFCafé\r\nNew'), /canceled/);
    assert.equal(get('note-text').value, 'My existing draft');
    assert.match(prompts[0], /unsaved changes/);
    allow = true;
    await importFile('new.txt', Buffer.from('\uFEFFCafé\r\nNew'), /Imported new.txt/);
    assert.equal(get('note-text').value, 'Café\nNew');
    assert.equal(get('note-name').textContent, saved.name);
    get('note-save').click();
    await until(() => get('note-status').textContent === 'Saved', 'Import saved');
    assert.equal(requests[0].command.text, 'Café\r\nNew');
});
