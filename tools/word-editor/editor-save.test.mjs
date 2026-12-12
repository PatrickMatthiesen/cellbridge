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
const revision = { name: 'Test file', version: 'v1', csrfToken: 'token-1', canEdit: true };
const word = {
    ...revision,
    paragraphs: [{
        source: 0, style: 'normal', align: 'left', readOnly: false,
        runs: [{ text: 'original', sourceRun: 0 }],
    }],
};
const workbook = {
    ...revision,
    sheets: [{
        name: 'Sheet1',
        cells: [{ address: 'A1', value: 'original', formula: null, readOnly: false }],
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

async function openEditor(t, name, data, post) {
    const markup = (await readAsset(name + '.html'))
        .replaceAll('{{documentId}}', id)
        .replaceAll('{{apiUrl}}', '/api/editor')
        .replaceAll('{{libraryUrl}}', '/library');
    const { window } = new JSDOM(markup, { url: origin + '/edit/' + id, runScripts: 'outside-only' });
    t.after(() => window.close());
    const { document } = window;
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
    window.fetch = async (_url, options) => {
        if (options.method !== 'POST') return Response.json(data);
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
        notice, status, requests, visited,
        get text() { return name === 'Word' ? field.textContent : field.value; },
        save: document.getElementById('save'),
        retry: document.getElementById('retry'),
        back: document.querySelector('.library-link'),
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

for (const [name, data, malformed] of [
    ['Word', word, { ...word, paragraphs: [null] }],
    ['Workbook', workbook, { ...workbook, sheets: [{ ...workbook.sheets[0], readOnlyRanges: null }] }],
    ['Slides', slides, { ...slides, deck: { ...slides.deck, slides: [{ shapes: null }] } }],
]) {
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
            editor.back.click();
            pending.resolve(response());
            await setImmediate();

            assert.equal(editor.status.textContent, 'Reload required');
            assert.equal(editor.save.disabled, true);
            assert.equal(editor.retry.hidden, true);
            assert.match(editor.notice.textContent, /may have saved.*Copy your edits.*reopen/i);
            assert.equal(editor.text, 'local draft');
            assert.equal(editor.requests[0].redirect, 'manual');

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
