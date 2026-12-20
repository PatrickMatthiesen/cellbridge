import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const readAsset = name => readFile(new URL(name, assets), 'utf8');
// jsdom does not execute module scripts. Bundle the Word entry point for window.eval.
const { outputFiles: [wordScript] } = await build({
    entryPoints: [fileURLToPath(new URL('word.js', assets))],
    bundle: true,
    format: 'iife',
    write: false,
});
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

async function openEditor(t, name, data, post, { fakeTimers = false } = {}) {
    const markup = (await readAsset(name + '.html'))
        .replaceAll('{{documentId}}', id)
        .replaceAll('{{apiUrl}}', '/api/editor')
        .replaceAll('{{libraryUrl}}', '/library');
    const { window } = new JSDOM(markup, { url: origin + '/edit/' + id, runScripts: 'outside-only' });
    t.after(() => window.close());
    const { document } = window;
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
    window.ResizeObserver = class { observe() {} };
    if (name === 'Word') {
        window.matchMedia = () => ({ matches: false });
        window.Range.prototype.getBoundingClientRect = () => new window.DOMRect();
        window.Range.prototype.getClientRects = () => [];
    }
    window.fetch = async (url, options) => {
        if (new URL(url, window.location.href).pathname === '/api/editor/presence') {
            return Response.json({ version: current.version, canWrite: current.canWrite, collaborators: [] });
        }
        if (options.method !== 'POST') return Response.json(current);
        requests.push(options);
        return post(requests.length);
    };
    const scripts = name === 'Workbook'
        ? ['workbook-client.js', 'workbook-summary.js', 'editor-session.js', 'workbook.js']
        : name === 'Slides' ? ['editor-session.js', 'slides.js'] : ['editor-session.js'];
    if (name === 'Workbook') {
        document.getElementById('grid').style.cssText =
            '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    }
    for (const script of scripts) window.eval(await readAsset(script));
    if (name === 'Word') window.eval(wordScript.text);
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
        assert.equal(editor.status.textContent, 'Unsaved changes');
        assert.deepEqual(editor.requests, []);
        assert.deepEqual(editor.visited, []);

        editor.connection(true);
        await editor.advance(1500);
        assert.equal(editor.requests.length, 1);
        assert.equal(editor.text, offlineDraft);
        assert.equal(editor.status.textContent, 'Autosaved');
    });

    for (const [action, save] of [
        ['the Save button', editor => editor.save.click()],
        ['the Save shortcut', editor => editor.saveShortcut()],
    ]) {
        test(name + ' can reconcile a held offline draft with ' + action, async t => {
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

            save(editor);
            await setImmediate();
            assert.deepEqual(editor.requests.map(request => JSON.parse(request.body).version), ['v1', 'v2']);
            assert.equal(editor.text, offlineDraft);
            assert.equal(editor.status.textContent, 'Saved');
        });
    }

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
    });

    for (const [outcome, response] of [
        ['HTTP 408', () => Response.json({ error: 'Request timed out.' }, { status: 408 })],
        ['an opaque redirect', () => Object.defineProperty(Response.error(), 'type', { value: 'opaqueredirect' })],
        ['HTTP 307', () => Response.redirect(origin + '/sign-in', 307)],
    ]) {
        test(name + ' requires reopening after a save receives ' + outcome, async t => {
            const pending = Promise.withResolvers();
            const editor = await openEditor(t, name, data, () => pending.promise);
            await editor.edit('local draft');
            editor.hide();
            await setImmediate();
            assert.equal(editor.requests.length, 1);
            editor.connection(false);
            editor.back.click();
            pending.resolve(response());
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
    }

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
