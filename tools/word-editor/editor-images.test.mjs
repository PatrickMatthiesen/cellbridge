import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { apiUrl, collaborative, openWord, paragraph, run } from './word.fixture.mjs';
import { openEditor, presenceRevision } from './slides-merge.fixture.mjs';

const imageDigest = 'A'.repeat(64);
const image = '/images/' + 'F'.repeat(64);
const wordPicture = { dataUrl: apiUrl + image, width: 144, height: 72, alt: 'Photo', align: 'center' };
const word = {
    ...collaborative, imageDigest,
    paragraphs: [paragraph(0, [run('Title', 0)]), paragraph(1, [], 'Picture'), paragraph(2, [], 'Picture')],
    layout: { blocks: [{}, { picture: wordPicture }, { picture: wordPicture }] },
};

test('Word peer refresh sends the current digest and restores omitted pictures', async t => {
    const fresh = structuredClone(word);
    fresh.version = 'peer';
    fresh.paragraphs[0] = paragraph(0, [run('Remote', 0)]);
    fresh.imagesReused = true;
    fresh.layout.blocks[1].picture.dataUrl = '';
    const fixture = await openWord(t, { data: word, fresh });
    await fixture.advance(5000, fresh.version);
    assert.equal(fixture.reads[1].headers['X-CellBridge-Image-Digest'], imageDigest);
    assert.match(fixture.editor.textContent, /Remote/);
    assert.deepEqual([...fixture.editor.querySelectorAll('img')].map(img => img.getAttribute('src')),
        [wordPicture.dataUrl, wordPicture.dataUrl]);
});

test('Slides peer refresh sends the current digest and reuses a document image', async t => {
    const data = { ...presenceRevision('initial'), imageDigest };
    data.deck.images = ['/api/slides' + image];
    data.deck.slides[0].shapes.push({
        id: 2, x: 50, y: 50, width: 50, height: 50, fontSize: 10,
        drawing: { image: 0, rotation: 0 }, paragraphs: [],
    });
    const fresh = structuredClone(data);
    fresh.version = 'peer';
    fresh.imagesReused = true;
    delete fresh.deck.images;
    fresh.deck.slides[0].shapes[0].paragraphs[0].text = 'Changed';
    const fixture = await openEditor(t, [data, fresh], { collaboration: true });
    const window = fixture.document.defaultView;
    const fetch = window.fetch;
    let digest;
    window.fetch = (url, options) => {
        if (url === '/api/slides') digest = options.headers['X-CellBridge-Image-Digest'];
        return fetch(url, options);
    };
    await fixture.advance(5000, fresh.version);
    assert.equal(digest, imageDigest);
    assert.equal(fixture.values()[0], 'Changed');
    assert.equal(fixture.document.querySelector('#canvas img').getAttribute('src'), data.deck.images[0]);
});

function picturedWord(letters) {
    return {
        ...word, presenceScope: undefined,
        paragraphs: [word.paragraphs[0], ...letters.map((_, i) => paragraph(i + 1, [], 'Picture'))],
        layout: { blocks: [{}, ...letters.map(letter => ({
            picture: { ...wordPicture, dataUrl: apiUrl + '/images/' + letter.repeat(64) },
        }))] },
    };
}

test('Word HTML export fetches four distinct pictures at a time and preserves repeated pictures in order', async t => {
    const letters = ['A', 'B', 'A', 'C', 'D', 'E', 'B', 'F'];
    const { byId, window } = await openWord(t, { data: picturedWord(letters) });
    const calls = [];
    const first = Promise.withResolvers();
    window.fetch = async (url, options) => {
        const letter = url.at(-1);
        calls.push({ letter, options });
        if (letter === 'A') await first.promise;
        return { ok: true, headers: new Headers({ 'Content-Type': 'image/png' }),
            blob: async () => new window.Blob([letter], { type: 'image/png' }) };
    };
    let file;
    window.URL.createObjectURL = blob => { file = blob; return 'blob:export'; };
    window.URL.revokeObjectURL = () => {};
    window.HTMLAnchorElement.prototype.click = () => {};
    byId('word-export-html').click();
    assert.deepEqual(calls.map(call => call.letter), ['A', 'B', 'C', 'D']);
    for (let i = 0; i < 20 && calls.length < 6; i++) await setImmediate();
    assert.deepEqual(calls.map(call => call.letter), ['A', 'B', 'C', 'D', 'E', 'F']);
    assert.equal(file, undefined);
    assert.equal(byId('word-export-html').disabled, true);
    first.resolve();
    for (let i = 0; i < 20 && !file; i++) await setImmediate();
    assert.equal(calls.length, 6);
    assert.equal(calls[0].options.mode, 'same-origin');
    assert.equal(calls[0].options.redirect, 'error');
    const html = await new Promise((resolve, reject) => {
        const reader = new window.FileReader();
        reader.onload = () => resolve(reader.result);
        reader.onerror = reject;
        reader.readAsText(file);
    });
    const parsed = new window.DOMParser().parseFromString(html, 'text/html');
    assert.deepEqual([...parsed.images].map(img => img.src), letters.map(letter => 'data:image/png;base64,' + btoa(letter)));
    assert.ok(!html.includes(apiUrl));
    assert.equal(byId('word-export-html').disabled, false);
});

test('Word HTML export aborts stalled pictures at the deadline without downloading a partial copy', async t => {
    const { byId, window } = await openWord(t, { data: picturedWord(['A', 'B', 'B', 'C', 'D', 'E']) });
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const signals = [];
    window.fetch = (url, { signal }) => {
        signals.push(signal);
        // The export must release the button even if a request never settles.
        return new Promise(() => {});
    };
    let downloaded = false;
    window.URL.createObjectURL = () => { downloaded = true; };
    byId('word-export-html').click();
    assert.equal(signals.length, 4);
    t.mock.timers.tick(30_000);
    await setImmediate();
    assert.ok(signals.every(signal => signal.aborted));
    assert.equal(signals.length, 4);
    assert.equal(downloaded, false);
    assert.equal(byId('word-export-html').disabled, false);
    assert.match(byId('notice-text').textContent, /Could not export/);
});

test('Word HTML export refuses an unavailable picture without downloading a broken copy', async t => {
    const { byId, window } = await openWord(t, { data: picturedWord(['A', 'B']) });
    let cancelled = false;
    window.fetch = async (url, { signal }) => {
        if (url.endsWith('A')) return new Response(null, { status: 403 });
        return new Promise((resolve, reject) => signal.addEventListener('abort', () => {
            cancelled = true;
            reject(signal.reason);
        }));
    };
    let downloaded = false;
    window.URL.createObjectURL = () => { downloaded = true; };
    byId('word-export-html').click();
    await setImmediate();
    assert.equal(cancelled, true);
    assert.equal(downloaded, false);
    assert.equal(byId('word-export-html').disabled, false);
    assert.match(byId('notice-text').textContent, /Could not export/);
});
