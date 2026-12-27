import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { closeAfterTest } from './test-assets.mjs';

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

async function start(t, initial, reply = () => undefined) {
    const html = template.replaceAll('{{assets}}', '/assets').replace('{{apiUrl}}', '/api/notes/test')
        .replace('{{libraryUrl}}', '/library');
    const { window } = new JSDOM(html, { url: 'https://notes.example/', runScripts: 'outside-only' });
    const requests = [];
    const unexpected = [];
    closeAfterTest(t, window, unexpected);
    window.TextEncoder = TextEncoder;
    window.confirm = () => true;
    window.fetch = async (url, options) => {
        const path = url.replace('/api/notes/test', '');
        if (path === '' && !options.method) return response(initial);
        const command = options.body ? JSON.parse(options.body) : null;
        requests.push({ path, command, csrf: options.headers['X-CellBridge-CSRF'] });
        const result = await reply(path, command);
        if (result !== undefined) return result;
        unexpected.push({ path, command });
        return response({ error: 'Unexpected request' }, 500);
    };
    window.eval(script);
    const get = id => window.document.getElementById(id);
    await until(() => !get('note-workspace').hidden, 'The note opened');
    const edit = text => {
        get('note-text').value = text;
        get('note-text').dispatchEvent(new window.Event('input'));
    };
    return { window, get, edit, requests };
}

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
    const older = { ...saved, revision: '9007199254740992', text: '# History', canWrite: false };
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
    assert.equal(get('note-text').value, saved.text);
    get('history-restore').click();
    await until(() => get('note-text').value === older.text && get('note-status').textContent === 'Saved', 'Restore completed');
    assert.equal(requests[2].command.revision, saved.revision);
    assert.equal(requests[2].command.lifecycleGeneration, saved.lifecycleGeneration);
    assert.equal(requests[2].command.text, undefined);
});
