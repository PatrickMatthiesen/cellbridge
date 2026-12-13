import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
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
const change = (paragraph, text, format) => ({ slide: 0, shape: 1, paragraph, text, ...(format && { format }) });
const post = (version, ...changes) => ({ method: 'POST', token: `token-${version}`, body: { version, changes } });
const presenceRevision = (version, texts) => ({ ...revision(version, texts), presenceScope: 'presence-deck' });
const formatFingerprint = (...runs) => createHash('sha256').update(JSON.stringify(runs)).digest('hex');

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
        key(target, key, options) {
            return target.dispatchEvent(new window.KeyboardEvent('keydown', {
                key, bubbles: true, cancelable: true, ...options,
            }));
        },
        controlValue(id, value) {
            const control = byId(id);
            control.focus();
            control.value = value;
            control.dispatchEvent(new window.Event('change', { bubbles: true }));
        },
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

test('Slides formats the active paragraph on the canvas, thumbnail and presentation', async t => {
    const original = revision('v1');
    const saved = revision('v2');
    const initial = { bold: false, italic: false, fontSize: 24, color: '#31567a', align: 'center' };
    const format = { bold: true, italic: true, fontSize: 37.25, color: '#BC1234', align: 'right' };
    original.deck.slides[0].shapes[0].paragraphs[1].format = initial;
    saved.deck.slides[0].shapes[0].paragraphs[1].format = format;
    const editor = await openEditor(t, [original, saved]);
    const [title, detail] = editor.fields();
    const size = editor.byId('font-size');
    const color = editor.byId('text-color');
    const right = editor.document.querySelector('[data-align="right"]');

    assert.equal(size.disabled, true);
    detail.focus();
    detail.setSelectionRange(1, 4, 'backward');
    assert.equal(size.value, '24');
    assert.equal(color.value, initial.color);
    assert.equal(editor.document.querySelector('[data-align="center"]').getAttribute('aria-pressed'), 'true');
    assert.equal(editor.key(detail, 'b', { ctrlKey: true }), false);
    assert.equal(editor.key(detail, 'i', { metaKey: true }), false);
    size.focus();
    size.value = '401';
    editor.key(size, 'Enter');
    assert.equal(size.value, '24');
    size.value = '37.25';
    editor.key(size, 'Enter');
    editor.controlValue('text-color', '#bc1234');
    right.click();
    assert.equal(editor.document.activeElement, detail);
    assert.deepEqual([detail.selectionStart, detail.selectionEnd, detail.selectionDirection], [1, 4, 'backward']);
    assert.equal(right.getAttribute('aria-pressed'), 'true');
    assert.equal(color.parentElement.style.getPropertyValue('--text-color'), '#bc1234');
    assert.equal(title.parentElement.style.fontWeight, '400');
    assert.equal(title.parentElement.style.textAlign, 'left');

    const thumb = editor.document.querySelectorAll('#thumbnails button:first-child p')[1];
    editor.byId('present').click();
    assert.equal(size.disabled, true);
    const presented = editor.byId('canvas').querySelectorAll('p')[1];
    for (const { style } of [detail.parentElement, thumb, presented]) {
        assert.equal(style.fontWeight, '700');
        assert.equal(style.fontStyle, 'italic');
        assert.equal(style.fontSize, '37.25cqw');
        assert.equal(style.color, 'rgb(188, 18, 52)');
        assert.equal(style.textAlign, 'right');
    }

    editor.byId('exit').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(1, 'Detail', format))]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides can apply the displayed size to a mixed paragraph and undo or redo before saving', async t => {
    const original = revision('v1');
    const saved = revision('v2');
    const source = original.deck.slides[0].shapes[0].paragraphs[0];
    source.format = saved.deck.slides[0].shapes[0].paragraphs[0].format = { fontSize: 21, color: '#E12645' };
    source.mixed = true;
    source.mixedProperties = ['fontSize'];
    const editor = await openEditor(t, [original, saved]);
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(2, 2);
    const mixed = editor.byId('format-mixed');
    assert.equal(mixed.textContent, 'Mixed formatting');
    assert.match(mixed.title, /whole paragraph.*mixed property.*saved.*Undo cannot restore/);

    editor.controlValue('font-size', '21');
    assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
    editor.byId('undo').click();
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    editor.byId('redo').click();
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { fontSize: 21 }))]);
    assert.equal(mixed.textContent, '');
    assert.equal(editor.byId('undo').disabled, true);
    assert.equal(editor.document.activeElement, field);
    assert.equal(field.selectionStart, 2);
});

test('Slides autosave blocks undo across saved mixed formatting and preserves later edits', async t => {
    const pending = Promise.withResolvers();
    const original = revision('v1');
    const saved = revision('v2', ['Title', 'Older detail', 'Footer', 'Another slide']);
    Object.assign(original.deck.slides[0].shapes[0].paragraphs[0], {
        mixed: true, mixedProperties: ['fontSize', 'color'],
    });
    Object.assign(saved.deck.slides[0].shapes[0].paragraphs[0], {
        format: { fontSize: 32 }, mixed: true, mixedProperties: ['color'],
    });
    const editor = await openEditor(t, [original, () => pending.promise], { collaboration: true });
    const [field] = editor.fields();
    const undo = editor.byId('undo');
    editor.edit(1, 'Older detail');
    field.focus();
    editor.controlValue('font-size', '32');
    await editor.advance(1500);

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { fontSize: 32 }), change(1, 'Older detail'))]);
    assert.equal(undo.disabled, true);
    editor.key(field, 'z', { ctrlKey: true });
    assert.equal(field.parentElement.style.fontSize, '32cqw');

    editor.controlValue('font-size', '36');
    editor.edit(2, 'Newer footer');
    pending.resolve(Response.json(saved));
    await setImmediate();
    assert.equal(undo.disabled, false);

    undo.click();
    assert.deepEqual(editor.values(), ['Title', 'Older detail', 'Footer']);
    assert.equal(field.parentElement.style.fontSize, '36cqw');
    undo.click();
    assert.equal(field.parentElement.style.fontSize, '32cqw');
    assert.equal(undo.disabled, true);
    assert.equal(editor.byId('save-status').textContent, 'Autosaved');
    editor.key(field, 'z', { ctrlKey: true });
    assert.deepEqual(editor.values(), ['Title', 'Older detail', 'Footer']);
    assert.equal(field.parentElement.style.fontSize, '32cqw');
    await editor.advance(1500);
    assert.equal(editor.requests.length, 2);
    assert.equal(editor.byId('format-mixed').textContent, 'Mixed formatting');
    editor.controlValue('font-size', '32');
    assert.equal(editor.byId('save-status').textContent, 'Autosaved');
    editor.byId('redo').click();
    assert.equal(field.parentElement.style.fontSize, '36cqw');
});

test('Slides keeps earlier text undo after saving uniform bold on a color-mixed paragraph', async t => {
    const original = revision('v1');
    const saved = revision('v2', ['Edited title', 'Detail', 'Footer', 'Another slide']);
    for (const data of [original, saved]) {
        Object.assign(data.deck.slides[0].shapes[0].paragraphs[0], {
            format: { bold: data === saved, fontSize: 24, color: '#FF0000' },
            mixed: true, mixedProperties: ['color'],
        });
    }
    const editor = await openEditor(t, [original, saved]);
    const [field] = editor.fields();
    const undo = editor.byId('undo');
    field.focus();
    editor.controlValue('font-size', '24');
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    editor.edit(0, 'Edited title');
    field.focus();
    editor.byId('bold').click();
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Edited title', { bold: true }))]);
    assert.equal(editor.byId('format-mixed').textContent, 'Mixed formatting');
    assert.equal(undo.disabled, false);
    undo.click();
    assert.equal(field.parentElement.style.fontWeight, '400');
    assert.equal(field.value, 'Edited title');
    undo.click();
    assert.equal(field.value, 'Title');
});

test('Slides keeps saved alignment undo and unsaved character redo for a mixed paragraph', async t => {
    const original = revision('v1');
    const aligned = revision('v2');
    const restored = revision('v3');
    for (const data of [original, aligned, restored]) {
        const [paragraph] = data.deck.slides[0].shapes[0].paragraphs;
        paragraph.mixed = true;
        paragraph.mixedProperties = ['italic'];
        paragraph.format = { align: data === aligned ? 'right' : 'left' };
    }
    const editor = await openEditor(t, [original, aligned, restored]);
    const [field] = editor.fields();
    const undo = editor.byId('undo');
    const redo = editor.byId('redo');
    field.focus();
    editor.document.querySelector('[data-align="right"]').click();
    editor.byId('italic').click();
    undo.click();
    editor.save();
    await setImmediate();
    assert.equal(undo.disabled, false);
    assert.equal(redo.disabled, false);
    assert.equal(field.parentElement.style.textAlign, 'right');

    redo.click();
    assert.equal(field.parentElement.style.fontStyle, 'italic');
    undo.click();
    undo.click();
    assert.equal(field.parentElement.style.textAlign, 'left');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { align: 'right' })),
        post('v2', change(0, 'Title', { align: 'left' }))]);
});

for (const align of ['just', 'justLow', 'dist', 'thaiDist']) {
    test(`Slides previews imported ${align} alignment and restores it with Undo`, async t => {
        const original = revision('v1');
        const aligned = revision('v2');
        const restored = revision('v3');
        for (const data of [original, aligned, restored]) {
            data.deck.slides[0].shapes[0].paragraphs[0].format = { align: data === aligned ? 'left' : align };
        }
        const editor = await openEditor(t, [original, aligned, restored]);
        const [field] = editor.fields();
        const thumb = editor.document.querySelector('#thumbnails button:first-child p');
        const left = editor.document.querySelector('[data-align="left"]');
        const lastLine = align === 'dist' || align === 'thaiDist' ? 'justify' : '';
        field.focus();
        assert.equal(left.getAttribute('aria-pressed'), 'false');
        assert.equal(field.parentElement.style.textAlign, 'justify');
        assert.equal(thumb.style.textAlign, 'justify');
        assert.equal(thumb.style.textAlignLast, lastLine);
        left.click();
        assert.equal(left.getAttribute('aria-pressed'), 'true');
        assert.equal(field.parentElement.style.textAlign, 'left');
        assert.equal(thumb.style.textAlignLast, '');
        editor.save();
        await setImmediate();

        editor.byId('undo').click();
        assert.equal(left.getAttribute('aria-pressed'), 'false');
        assert.equal(field.parentElement.style.textAlign, 'justify');
        assert.equal(thumb.style.textAlign, 'justify');
        assert.equal(thumb.style.textAlignLast, lastLine);
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { align: 'left' })),
            post('v2', change(0, 'Title', { align }))]);
        assert.equal(editor.byId('save-status').textContent, 'Saved');
    });
}

test('Slides preserves an imported font size above the toolbar limit when editing another property', async t => {
    const original = revision('v1');
    const saved = revision('v2');
    const resized = revision('v3');
    const undone = revision('v4');
    for (const data of [original, saved, resized, undone]) {
        const [shape] = data.deck.slides[0].shapes;
        shape.fontSize = 24;
        shape.paragraphs[1].format = {
            fontSize: data === resized || data === undone ? 36 : 450,
            italic: data === saved || data === resized,
        };
    }
    const editor = await openEditor(t, [original, saved, resized, undone]);
    const [title, field] = editor.fields();
    const size = editor.byId('font-size');
    field.focus();
    assert.equal(title.parentElement.style.fontSize, '24cqw');
    assert.equal(field.parentElement.style.fontSize, '450cqw');
    assert.equal(size.value, '');
    assert.equal(size.disabled, false);
    assert.match(size.title, /450 pt.*1 to 400 pt/);
    editor.byId('italic').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(1, 'Detail', { italic: true }))]);
    assert.equal(field.parentElement.style.fontSize, '450cqw');
    assert.equal(size.value, '');
    assert.equal(editor.byId('save-status').textContent, 'Saved');

    editor.controlValue('font-size', '36');
    assert.equal(size.title, '');
    editor.byId('undo').click();
    assert.equal(field.parentElement.style.fontSize, '450cqw');
    assert.equal(size.value, '');
    editor.byId('redo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), post('v2', change(1, 'Detail', { fontSize: 36 })));
    editor.byId('undo').click();
    assert.equal(field.parentElement.style.fontSize, '36cqw');
    assert.equal(field.parentElement.style.fontStyle, 'normal');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), post('v3', change(1, 'Detail', { italic: false })));
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides rebases formatting without losing text and formatting edited during the save', async t => {
    const firstSave = Promise.withResolvers();
    const secondSave = Promise.withResolvers();
    const first = revision('v2');
    first.deck.slides[0].shapes[0].paragraphs[0].format = { bold: true, color: '#E12645' };
    const second = revision('v3', ['Edited title', 'Detail', 'Footer', 'Another slide']);
    second.deck.slides[0].shapes[0].paragraphs[0].format = { bold: false, italic: true, color: '#E12645' };
    const editor = await openEditor(t, [revision('v1'), () => firstSave.promise, () => secondSave.promise]);
    const [field] = editor.fields();
    field.focus();
    editor.byId('bold').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { bold: true }))]);
    editor.byId('undo').click();
    editor.byId('italic').click();
    editor.edit(0, 'Edited title');
    field.focus();
    field.setSelectionRange(3, 5);
    firstSave.resolve(Response.json(first));
    await setImmediate();

    assert.equal(editor.byId('save-status').textContent, 'Saving…');
    assert.equal(field.value, 'Edited title');
    assert.equal(field.parentElement.style.fontWeight, '400');
    assert.equal(field.parentElement.style.fontStyle, 'italic');
    assert.equal(field.parentElement.style.color, 'rgb(225, 38, 69)');
    assert.equal(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [3, 5]);
    assert.deepEqual(editor.requests, [get,
        post('v1', change(0, 'Title', { bold: true })),
        post('v2', change(0, 'Edited title', { bold: false, italic: true })),
    ]);
    secondSave.resolve(Response.json(second));
    await setImmediate();
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides treats remote formatting on the same paragraph as a conflict', async t => {
    const remote = revision('v2');
    remote.deck.slides[0].shapes[0].paragraphs[0].format = { italic: true };
    const editor = await openEditor(t, [revision('v1'), conflict, remote]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get]);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.equal(editor.fields()[0].value, 'Local title');
});

for (const remoteSize of [24, 32]) {
    test(`Slides refuses a retry when a hidden run size changes to ${remoteSize}`, async t => {
        const original = revision('v1');
        const remote = revision('v2');
        const firstRun = { fontSize: 24, color: '#FF0000' };
        for (const data of [original, remote]) {
            const fontSize = data === original ? 36 : remoteSize;
            Object.assign(data.deck.slides[0].shapes[0].paragraphs[0], {
                format: firstRun,
                mixed: true,
                mixedProperties: fontSize === 24 ? ['color'] : ['fontSize', 'color'],
                formatFingerprint: formatFingerprint(firstRun, { fontSize, color: '#0000FF' }),
            });
        }
        const editor = await openEditor(t, [original, conflict, remote]);
        const [field] = editor.fields();
        field.focus();
        editor.controlValue('font-size', '48');
        editor.save();
        await setImmediate();

        assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { fontSize: 48 })), get]);
        assert.equal(editor.byId('save-status').textContent, 'Reload required');
        assert.equal(field.parentElement.style.fontSize, '48cqw');
    });
}

test('Slides uses the saved run formatting fingerprint on the next retry', async t => {
    const original = revision('v1');
    const saved = revision('v2');
    const fresh = revision('v3', ['Title', 'Peer detail', 'Footer', 'Another slide']);
    const retried = revision('v4', ['Local title', 'Peer detail', 'Footer', 'Another slide']);
    for (const data of [original, saved, fresh, retried]) {
        const italic = data !== original;
        const firstRun = { italic, color: '#FF0000' };
        const [paragraph] = data.deck.slides[0].shapes[0].paragraphs;
        Object.assign(paragraph, {
            format: firstRun, mixed: true, mixedProperties: ['color'],
            formatFingerprint: formatFingerprint({ ...firstRun, length: paragraph.text.length - 2 },
                { italic, color: '#0000FF', length: 2 }),
        });
    }
    const editor = await openEditor(t, [original, saved, conflict, fresh, retried]);
    editor.fields()[0].focus();
    editor.byId('italic').click();
    editor.save();
    await setImmediate();
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    const local = change(0, 'Local title');
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { italic: true })),
        post('v2', local), get, post('v3', local)]);
    assert.deepEqual(editor.values(), ['Local title', 'Peer detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides reconciles remote formatting on a different paragraph of the same shape', async t => {
    const original = revision('v1');
    const remote = revision('v2');
    const saved = revision('v3');
    for (const data of [original, remote, saved]) {
        const [shape] = data.deck.slides[0].shapes;
        const [title, detail, footer] = shape.paragraphs;
        shape.bold = data !== original;
        title.format = { bold: shape.bold };
        detail.format = { bold: false, italic: data === saved };
        footer.format = { bold: false };
    }
    const editor = await openEditor(t, [original, conflict, remote, saved]);
    const [title, detail] = editor.fields();
    detail.focus();
    editor.byId('italic').click();
    editor.save();
    await setImmediate();

    const patch = change(1, 'Detail', { italic: true });
    assert.deepEqual(editor.requests, [get, post('v1', patch), get, post('v2', patch)]);
    assert.equal(title.parentElement.style.fontWeight, '700');
    assert.equal(detail.parentElement.style.fontWeight, '400');
    assert.equal(detail.parentElement.style.fontStyle, 'italic');
    assert.equal(editor.document.activeElement, detail);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides refreshes formatting, retains the active paragraph, and disables controls on read-only content', async t => {
    const remote = presenceRevision('v2');
    const readOnly = presenceRevision('v3');
    remote.deck.slides[0].shapes[0].paragraphs[0].format = { italic: true, fontSize: 48 };
    readOnly.deck.slides[0].shapes[0].paragraphs[0] = {
        text: 'Title', readOnly: true, format: { bold: true, align: 'right' },
    };
    const editor = await openEditor(t, [presenceRevision('v1'), remote, readOnly], { collaboration: true });
    const size = editor.byId('font-size');
    editor.fields()[0].focus();
    size.focus();
    size.value = '30';
    await editor.advance(5000, 'v2');
    assert.deepEqual(editor.requests, [get]);
    editor.key(size, 'Escape');
    size.focus();
    await editor.advance(5000, 'v2');
    assert.equal(editor.document.activeElement, size);
    assert.equal(size.value, '48');
    assert.equal(editor.byId('italic').getAttribute('aria-pressed'), 'true');
    assert.equal(editor.fields()[0].parentElement.style.fontStyle, 'italic');

    await editor.advance(5000, 'v3');
    assert.deepEqual(editor.requests, [get, get, get]);
    assert.equal(size.disabled, true);
    assert.equal(editor.byId('bold').disabled, true);
    assert.equal(editor.document.activeElement, editor.byId('canvas'));
    const line = editor.byId('canvas').querySelector('p');
    assert.equal(line.style.fontWeight, '700');
    assert.equal(line.style.textAlign, 'right');
});

test('Slides saves formatting on empty appended placeholders and uses their materialized IDs', async t => {
    const first = revision('v2');
    const second = revision('v3');
    for (const data of [first, second]) {
        const title = placeholderShape(-1, 4);
        title.paragraphs[0].format = { italic: true, bold: data === first };
        const body = placeholderShape(-2, 2);
        body.paragraphs[0].format = { align: 'center' };
        data.deck.slides.push({ slideId: 258, shapes: [body, title] });
    }
    const editor = await openEditor(t, [revision('v1'), first, second]);
    editor.byId('new-slide').click();
    editor.byId('italic').click();
    editor.fields()[1].focus();
    editor.document.querySelector('[data-align="center"]').click();
    editor.save();
    await setImmediate();
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    editor.fields()[0].focus();
    editor.byId('bold').click();
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1',
        { slide: 2, shape: 0, paragraph: 0, text: '' },
        { slide: 2, shape: -1, paragraph: 0, text: '', format: { italic: true } },
        { slide: 2, shape: -2, paragraph: 0, text: '', format: { align: 'center' } }),
    post('v2', { slide: 2, shape: 4, paragraph: 0, text: '', format: { bold: false } })]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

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
