import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest } from './test-assets.mjs';

const source = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/editor-versions.js', import.meta.url);
const icons = await readFile(new URL('editor-icons.js', source), 'utf8');
const { outputFiles: [{ text: code }] } = await build({
    entryPoints: [fileURLToPath(source)], bundle: true, write: false, format: 'iife',
    globalName: 'versions', define: { 'window.location.assign': 'recordNavigation' }
});
const apiUrl = 'https://host.test/base/api/file';
const currentRevision = '18446744073709551614';
const older = '18446744073709551613';
const item = revision => ({ revision, modifiedUtc: '2026-04-14T08:03:00Z', author: '<img src=x>', size: 2048 });
const page = {
    version: 'current-package', currentRevision, csrfToken: 'list-token', canRestore: true,
    items: [item(currentRevision), item(older)], nextOffset: null
};

function setup(t, replies, { revision = null, beforeOpen = async () => true, loadedVersion = () => 'loaded', editor = 'word' } = {}) {
    const url = new URL('https://host.test/base/edit/file?returnUrl=%2Fbase%2Fhome#stale');
    if (revision) url.searchParams.set('revision', revision);
    const { window } = new JSDOM('<header class="masthead"><button id="version-history"></button></header><main><textarea></textarea></main>', {
        url: url.href, runScripts: 'outside-only'
    });
    closeAfterTest(t, window);
    const { document } = window;
    const calls = [];
    const destinations = [];
    window.TextDecoder = TextDecoder;
    window.recordNavigation = href => destinations.push(href);
    window.fetch = async (target, options) => {
        calls.push({ target, ...options });
        const reply = await replies.shift();
        if (typeof reply === 'number') return { ok: false, status: reply };
        if (reply === 'offline') throw new window.TypeError();
        return reply instanceof Response ? reply : Response.json(reply);
    };
    const button = document.querySelector('button');
    window.eval(icons);
    window.eval(code + '\nwindow.bindVersions = versions.bindVersions;');
    window.bindVersions({ button, apiUrl, revision, beforeOpen, loadedVersion, editor });
    const panel = document.getElementById(button.getAttribute('aria-controls'));
    const control = label => [...panel.querySelectorAll('button')].find(node =>
        !node.closest('[hidden]') && (node.textContent === label || node.getAttribute('aria-label') === label));
    const status = () => panel.querySelector('[role=status]').textContent;
    return { window, document, button, panel, control, status, calls, destinations };
}

test('the nonmodal panel pages safely, keeps editor shortcuts out and restores focus', async t => {
    const { window, document, button, panel, control, calls } = setup(t, [
        { ...page, nextOffset: 2 }, { ...page, items: [item('1')] }
    ]);
    assert.ok(panel.matches('body > aside[hidden]'));
    assert.equal(calls.length, 0);
    button.click();
    assert.equal(button.getAttribute('aria-expanded'), 'true');
    assertSameNode(document.activeElement, control('Close version history'));
    await setImmediate();
    assert.equal(panel.querySelector('[aria-current=true] time').dateTime, page.items[0].modifiedUtc);
    assert.match(panel.querySelector('li').textContent, /Current/);
    assertNoNode(panel.querySelector('img'));
    assert.equal(panel.querySelector('bdi').textContent, '<img src=x>');
    assert.ok(!control('Restore this version'));
    control('Show older versions').focus();
    control('Show older versions').click();
    await setImmediate();
    assert.deepEqual(calls.map(call => call.target), [apiUrl + '/versions?offset=0', apiUrl + '/versions?offset=2']);
    assert.ok(calls.every(call => call.credentials === 'same-origin' && call.redirect === 'error'));
    assert.equal(panel.querySelectorAll('li').length, 3);
    assertSameNode(document.activeElement, panel.querySelector('li:last-child button'));
    assert.ok(!control('Show older versions'));
    let leaked = false;
    document.addEventListener('keydown', () => { leaked = true; });
    for (const key of ['ArrowDown', 'Escape']) {
        document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', { bubbles: true, key }));
    }
    assert.ok(!leaked && panel.hidden);
    assert.equal(button.getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, button);
});

test('closing history discards late list responses and cancels pending navigation', async t => {
    const first = Promise.withResolvers();
    const flush = Promise.withResolvers();
    const { button, calls, panel, destinations } = setup(t, [first.promise, page], { beforeOpen: () => flush.promise });
    button.click();
    button.click();
    assert.ok(calls[0].signal.aborted);
    button.click();
    await setImmediate();
    first.resolve({ ...page, items: [item('1')] });
    await setImmediate();
    assert.equal(panel.querySelectorAll('li').length, 2);
    panel.querySelector('li button').click();
    button.click();
    flush.resolve(true);
    await setImmediate();
    assert.deepEqual(destinations, []);
});

test('opening a preview waits for pending changes and keeps the editor path and unrelated query', async t => {
    let attempts = 0;
    const { panel, button, destinations, status } = setup(t, [page], { beforeOpen: async () => ++attempts > 1 });
    button.click();
    await setImmediate();
    const open = panel.querySelector('li button');
    open.click();
    open.click();
    await setImmediate();
    assert.equal(attempts, 1);
    assert.equal(destinations.length, 0);
    assert.match(status(), /save/i);
    open.click();
    await setImmediate();
    assert.deepEqual(destinations, ['https://host.test/base/edit/file?returnUrl=%2Fbase%2Fhome&revision=' + older]);
});

test('readers can leave a preview but cannot restore it', async t => {
    const { panel, control, destinations } = setup(t, [{ ...page, canRestore: false }], { revision: older });
    await setImmediate();
    assert.ok(!panel.hidden);
    assert.match(panel.querySelector('[aria-current=true]').textContent, /Preview/);
    assert.ok(!control('Restore this version'));
    control('Return to latest').click();
    await setImmediate();
    assert.deepEqual(destinations, ['https://host.test/base/edit/file?returnUrl=%2Fbase%2Fhome']);
});

test('restore requires a loaded preview, confirmation and the original list preconditions', async t => {
    let loaded = null;
    const { document, window, control, calls, destinations } = setup(t,
        [page, { revision: '18446744073709551615', version: 'restored' }],
        { revision: older, loadedVersion: () => loaded });
    await setImmediate();
    assert.ok(!control('Restore this version'));
    loaded = 'preview-package';
    document.dispatchEvent(new window.Event('editor-version-ready'));
    control('Restore this version').click();
    control('Cancel').click();
    assert.equal(calls.length, 1);
    control('Restore this version').click();
    const confirm = control('Confirm restore');
    confirm.click();
    confirm.click();
    await setImmediate();
    assert.equal(calls.length, 2);
    const request = calls[1];
    assert.equal(request.target, apiUrl + '/versions/' + older + '/restore');
    assert.equal(request.method, 'POST');
    assert.equal(request.credentials, 'same-origin');
    assert.equal(request.redirect, 'error');
    assert.equal(request.headers['X-CellBridge-CSRF'], page.csrfToken);
    assert.deepEqual(JSON.parse(request.body), { version: page.version, currentRevision, sourceVersion: loaded });
    assert.deepEqual(destinations, ['https://host.test/base/edit/file?returnUrl=%2Fbase%2Fhome']);
});

test('a concurrent change invalidates confirmation even when package hashes match', async t => {
    const moved = { ...page, currentRevision: '18446744073709551615' };
    const { control, status, calls, destinations } = setup(t,
        [{ ...page, nextOffset: 2 }, moved, moved, 409, moved], { revision: older });
    await setImmediate();
    control('Show older versions').click();
    await setImmediate();
    assert.match(status(), /changed/);
    assert.ok(!control('Restore this version'));
    control('Reload history').click();
    await setImmediate();
    control('Restore this version').click();
    control('Confirm restore').click();
    await setImmediate();
    assert.match(status(), /changed/);
    assert.ok(!control('Restore this version') && !control('Confirm restore'));
    assert.equal(destinations.length, 0);
    control('Reload history').click();
    await setImmediate();
    assert.ok(control('Restore this version'));
    assert.equal(calls.filter(call => call.method === 'POST').length, 1);
});

test('retry distinguishes unsupported history, denied access and a network outage', async t => {
    const { button, control, status } = setup(t, [501, 403, 'offline', page]);
    button.click();
    for (const reason of [/support/, /permission/, /connection/]) {
        await setImmediate();
        assert.match(status(), reason);
        control('Reload history').click();
    }
    await setImmediate();
    assert.equal(status(), '');
});

const word = (version, ...paragraphs) => ({
    version,
    paragraphs: paragraphs.map(text => ({ runs: [{ text }] }))
});

test('comparison pins the saved revisions, shows text safely and keeps an editor draft intact', async t => {
    let beforeOpenCalls = 0;
    const { button, calls, control, document, destinations, panel } = setup(t, [
        page, word('old', 'Hello', 'Old <img src=x>'), word(page.version, 'Hello', 'New <script>value</script>'), page
    ], { beforeOpen: async () => ++beforeOpenCalls });
    const draft = document.querySelector('textarea');
    draft.value = 'local draft';
    button.click();
    await setImmediate();
    control('Compare versions').click();
    const [before, after] = panel.querySelectorAll('select');
    assertSameNode(document.activeElement, before);
    assert.equal(before.labels[0].textContent.startsWith('Before'), true);
    assert.equal(before.value, older);
    assert.equal(after.value, currentRevision);
    control('Compare saved versions').click();
    await setImmediate();
    const results = panel.querySelector('.editor-versions-compare-results');
    assert.match(results.textContent, /Paragraph 2/);
    assert.match(results.querySelector('del').textContent, /Old <img/);
    assert.match(results.querySelector('ins').textContent, /New <script>/);
    assertNoNode(results.querySelector('img, script'));
    assert.equal(panel.querySelector('.editor-versions-compare-status').textContent, '1 difference.');
    assert.deepEqual(calls.map(call => call.target), [
        apiUrl + '/versions?offset=0', apiUrl + '/versions/' + older,
        apiUrl + '/versions/' + currentRevision, apiUrl + '/versions?offset=0'
    ]);
    assert.ok(calls.every(call => !call.method && call.cache === 'no-store' &&
        call.credentials === 'same-origin' && call.redirect === 'error'));
    assert.equal(draft.value, 'local draft');
    assert.equal(beforeOpenCalls, 0);
    assert.deepEqual(destinations, []);
});

test('pagination adds historical targets and changing a selection clears the previous result', async t => {
    const { button, calls, control, panel, window } = setup(t, [
        { ...page, nextOffset: 2 }, { ...page, items: [item('2')] },
        word('old', 'same text'), word('even older', 'same text'), { ...page, currentRevision: '999', version: 'new-head' }
    ]);
    button.click();
    await setImmediate();
    control('Compare versions').click();
    control('Show older versions').click();
    await setImmediate();
    const [before, after] = panel.querySelectorAll('select');
    assert.equal(before.value, older);
    after.value = '2';
    after.dispatchEvent(new window.Event('change'));
    control('Compare saved versions').click();
    await setImmediate();
    assert.equal(calls[3].target, apiUrl + '/versions/2');
    const result = panel.querySelector('.editor-versions-compare-status');
    assert.match(result.textContent, /No differences found in the content available/);
    assert.match(panel.querySelector('.editor-versions-compare-help:not([hidden])').textContent, /Formatting/);
    after.value = before.value;
    after.dispatchEvent(new window.Event('change'));
    assert.match(result.textContent, /Choose two different saved versions/);
    assert.equal(control('Compare saved versions').getAttribute('aria-disabled'), 'true');
    control('Compare saved versions').click();
    assert.equal(calls.length, 5);
});

test('cancel and close abort both reads and ignore completed replies from a superseded request', async t => {
    const first = [Promise.withResolvers(), Promise.withResolvers()];
    const second = [Promise.withResolvers(), Promise.withResolvers()];
    const { button, calls, control, document, panel } = setup(t, [
        page, ...first.map(item => item.promise), ...second.map(item => item.promise), page
    ]);
    button.click();
    await setImmediate();
    control('Compare versions').click();
    control('Compare saved versions').click();
    control('Cancel comparison').click();
    assertSameNode(document.activeElement, control('Compare saved versions'));
    assert.ok(calls.slice(1).every(call => call.signal.aborted));
    control('Compare saved versions').click();
    first.forEach(item => item.resolve(word('late', 'Never render')));
    await setImmediate();
    assert.match(panel.querySelector('.editor-versions-compare-status').textContent, /Loading/);
    button.click();
    assert.ok(calls.slice(3).every(call => call.signal.aborted));
    button.click();
    second.forEach(item => item.resolve(word('late', 'Never render')));
    await setImmediate();
    assert.equal(calls.length, 6);
    assert.ok(!control('Cancel comparison'));
    assert.equal(panel.querySelector('.editor-versions-compare-results').textContent, '');
});

test('a partial read clears comparison output and a late permission check revokes the pane contents', async t => {
    const { button, calls, control, panel, status } = setup(t, [
        page, word('old', 'private old text'), 410,
        word('old', 'private old text'), word(page.version, 'private current text'), 403
    ]);
    button.click();
    await setImmediate();
    control('Compare versions').click();
    control('Compare saved versions').click();
    await setImmediate();
    assert.match(panel.querySelector('.editor-versions-compare-status').textContent, /no longer available/);
    assert.doesNotMatch(panel.textContent, /private old text/);
    assert.ok(calls[1].signal.aborted);
    control('Compare saved versions').click();
    await setImmediate();
    assert.match(status(), /permission/);
    assert.ok(control('Reload history'));
    assertNoNode(panel.querySelector('.editor-versions-list li'));
    assert.doesNotMatch(panel.textContent, /private (old|current) text/);
});

test('a changed head, including a new revision with the same version token, requires a history reload', async t => {
    const { button, control, panel, status } = setup(t, [
        page, word('old', 'Before'), word(page.version, 'After'), { ...page, currentRevision: '999' }
    ]);
    button.click();
    await setImmediate();
    control('Compare versions').click();
    control('Compare saved versions').click();
    await setImmediate();
    assert.match(status(), /current version changed/i);
    assert.ok(control('Reload history'));
    assert.equal(panel.querySelector('.editor-versions-compare-results').textContent, '');
});

test('a large streamed projection cancels without parsing or displaying the partial side', async t => {
    let canceled = false;
    const chunk = new Uint8Array(1024 * 1024);
    const stream = new ReadableStream({
        pull(controller) { controller.enqueue(chunk); },
        cancel() { canceled = true; }
    });
    const { button, control, panel } = setup(t, [
        page, new Response(stream), word(page.version, 'Never render')
    ]);
    button.click();
    await setImmediate();
    control('Compare versions').click();
    control('Compare saved versions').click();
    await setImmediate();
    assert.ok(canceled);
    assert.match(panel.querySelector('.editor-versions-compare-status').textContent, /exceeds the comparison size limit/);
    assert.equal(panel.querySelector('.editor-versions-compare-results').textContent, '');
});

test('workbook and presentation comparisons show labeled version values', async t => {
    const workbook = (version, formula) => ({
        version,
        sheets: [{ name: 'Budget', cells: [{ address: 'A3', value: '10', formula, rawType: 'formula', resultType: 'number' }] }]
    });
    const slides = (version, text) => ({
        version,
        deck: { slides: [{ slideId: 256, shapes: [{ id: 2, paragraphs: [{ text }] }] }] }
    });
    for (const [editor, old, current, expected] of [
        ['workbook', workbook('old', '=A1'), workbook(page.version, '=SUM(A1:A2)'), /Budget · A3.*Before.*Formula=A1.*After.*Formula=SUM\(A1:A2\)/],
        ['slides', slides('old', 'Old title'), slides(page.version, 'New title'), /Slide 1 · Shape 1 · Paragraph 1.*BeforeOld titleAfterNew title/]
    ]) {
        const { button, control, panel } = setup(t, [page, old, current, page], { editor });
        button.click();
        await setImmediate();
        control('Compare versions').click();
        control('Compare saved versions').click();
        await setImmediate();
        assert.match(panel.querySelector('.editor-versions-compare-results').textContent, expected);
    }
});
