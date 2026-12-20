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
const postEdit = (version, kind, slide, fields = {}) =>
    ({ method: 'POST', token: `token-${version}`, body: { version, edit: { kind, slide, ...fields } } });
const presenceRevision = (version, texts) => ({ ...revision(version, texts), presenceScope: 'presence-deck' });
const formatFingerprint = (...runs) => createHash('sha256').update(JSON.stringify(runs)).digest('hex');

function groupedRevision(version, texts) {
    const data = revision(version, texts);
    const shapes = data.deck.slides[0].shapes;
    Object.assign(shapes[0], {
        id: 12, groupPath: [9, 10], groupMatrix: { a: 0, b: 2, c: -1, d: 0 },
    });
    shapes.push(shape(['Outside the group']));
    return data;
}

const groupedChange = (paragraph, text, format) => ({ ...change(paragraph, text, format), shape: 12 });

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

async function openEditor(t, responders, { collaboration = false, observeThumbnails = false } = {}) {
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
    // jsdom exposes the dialog element but does not implement its modal methods.
    for (const dialog of document.querySelectorAll('dialog')) {
        dialog.showModal ??= () => { dialog.open = true; };
        dialog.close ??= () => { dialog.open = false; };
    }
    let thumbnailObserver;
    if (observeThumbnails) {
        window.IntersectionObserver = class {
            targets = new Set();

            constructor(callback, { root }) {
                this.callback = callback;
                this.root = root;
                thumbnailObserver = this;
            }

            observe(target) { this.targets.add(target); }
            unobserve(target) { this.targets.delete(target); }
            disconnect() { this.targets.clear(); }
            takeRecords() { return []; }
            show(target, isIntersecting) { this.callback([{ target, isIntersecting }]); }
        };
    }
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
        requests, presenceRequests, refreshSignals, document, byId, fields, snapshot, thumbnailObserver,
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
        input(id, value) {
            const field = byId(id);
            field.value = value;
            field.dispatchEvent(new window.Event('input', { bubbles: true }));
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

test('Slides renders pictures only for visible and selected thumbnails, including during presentation', async t => {
    const data = revision('v1');
    const picture = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jPscAAAAASUVORK5CYII=';
    data.deck.images = [picture];
    for (const slide of data.deck.slides) {
        slide.shapes.push({ ...shape([]), id: 2, drawing: { image: 0, rotation: 0 } });
    }
    data.deck.slides.push({ shapes: [shape(['Last slide'])] });
    const editor = await openEditor(t, [data], { observeThumbnails: true });
    const { byId, thumbnail, thumbnailObserver: observer } = editor;
    const rail = byId('thumbnails');
    const [first, second, last] = rail.children;
    const canvas = byId('canvas');

    assert.equal(observer.root, rail);
    assert.deepEqual([...observer.targets], [first, second, last]);
    assert.equal(rail.querySelectorAll('img').length, 1);
    assert.equal(thumbnail(1), '');
    assert.equal(second.getAttribute('aria-label'), 'Slide 2');
    for (const img of [first.querySelector('img'), canvas.querySelector('img')]) {
        assert.equal(img.getAttribute('src'), picture);
        assert.equal(img.getAttribute('decoding'), 'async');
    }

    observer.show(second, true);
    assert.equal(thumbnail(1), 'Another slide');
    observer.show(second, false);
    assert.equal(thumbnail(1), '');
    observer.show(first, false);
    assert.equal(thumbnail(0), 'TitleDetailFooter');

    last.focus();
    last.click();
    assert.equal(last.getAttribute('aria-current'), 'true');
    assert.equal(thumbnail(0), '');
    assert.equal(thumbnail(2), 'Last slide');
    assert.deepEqual(editor.values(), ['Last slide']);
    byId('present').click();
    editor.key(canvas, 'ArrowLeft');
    assert.equal(byId('position').value, 'Slide 2 of 3');
    assert.equal(canvas.querySelector('p').textContent, 'Another slide');
    assert.equal(thumbnail(1), 'Another slide');
    assert.equal(thumbnail(2), '');
    byId('exit').click();
    assert.deepEqual(editor.values(), ['Another slide']);
});

test('Slides uses projected preset paths and their paints on the canvas, thumbnails and in presentation', async t => {
    const data = revision('v1');
    const [arrow] = data.deck.slides[0].shapes;
    const path = 'M0 5 L35 5 L35 0 L50 10 L35 20 L35 15 L0 15 Z';
    Object.assign(arrow, { height: 20, drawing: {
        geometry: 'rightArrow', rotation: 90, flipHorizontal: true, stroke: '#123456', strokeWidth: 2, dash: 'dash',
        gradient: { angle: 0, scaled: true, stops: [{ offset: 0, color: '#ffffff' }, { offset: 1, color: '#000000' }] },
        paths: [{ data: path, fill: true, stroke: true }],
    } });
    const [flowchart] = data.deck.slides[1].shapes;
    const frame = 'M0 0 L50 0 L50 50 L0 50 Z';
    const bars = 'M6.25 0 L6.25 50 M43.75 0 L43.75 50';
    Object.assign(flowchart, {
        groupPath: [19], groupMatrix: { a: 0, b: -1, c: 2, d: 0 },
        drawing: { geometry: 'flowChartPredefinedProcess', fill: '#abcdef', stroke: '#123456', strokeWidth: 2,
            paths: [{ data: frame, fill: true, stroke: true }, { data: bars, fill: false, stroke: true }] },
    });
    const { byId, fields, thumbnailObserver } = await openEditor(t, [data], { observeThumbnails: true });
    const canvas = byId('canvas');
    const [first, second] = byId('thumbnails').children;

    function checkArrow(container) {
        const svg = container.querySelector('svg.shape-drawing');
        const outline = svg.querySelector('path');
        assert.equal(svg.getAttribute('viewBox'), '0 0 50 20');
        assert.equal(svg.parentElement.style.transform, 'rotate(90deg) scale(-1, 1)');
        assert.equal(outline.getAttribute('d'), path);
        assert.equal(outline.getAttribute('fill'), `url(#${svg.querySelector('linearGradient').id})`);
        assert.equal(outline.getAttribute('stroke'), '#123456');
        assert.equal(outline.getAttribute('stroke-dasharray'), '8 6');
    }

    function checkFlowchart(container) {
        const svg = container.querySelector('svg.shape-drawing');
        const [outline, dividers] = svg.querySelectorAll('path');
        assert.equal(svg.parentElement.style.transform, 'matrix(0, -1, 2, 0, 0, 0)');
        assert.equal(outline.getAttribute('d'), frame);
        assert.equal(outline.getAttribute('fill'), '#abcdef');
        assert.equal(dividers.getAttribute('d'), bars);
        assert.equal(dividers.getAttribute('fill'), 'none');
        assert.equal(dividers.getAttribute('stroke'), '#123456');
    }

    assert.equal(fields()[0].value, 'Title');
    checkArrow(canvas);
    checkArrow(first);
    thumbnailObserver.show(second, true);
    checkFlowchart(second);
    byId('present').click();
    checkArrow(canvas);
    assert.equal(canvas.querySelector('p').textContent, 'Title');
    second.click();
    checkFlowchart(canvas);
    assert.equal(canvas.querySelector('p').textContent, 'Another slide');
});

test('Slides renders open connectors with arrows, dashes and flips in all slide views', async t => {
    const data = revision('v1');
    const bent = 'M0 0 L12.5 0 L12.5 50 L50 50';
    const curved = 'M0 0 C0 0 0 25 0 50';
    for (const [slide, geometry, width, path] of [
        [0, 'bentConnector3', 50, bent],
        [1, 'curvedConnector2', 0, curved],
    ]) {
        data.deck.slides[slide].shapes.push({
            ...shape([]), id: 20, width,
            drawing: { geometry, rotation: 30, flipHorizontal: true, flipVertical: true,
                fill: '#2468ac', stroke: '#123456', strokeWidth: 2, dash: 'dash', head: 'triangle', tail: 'arrow',
                paths: [{ data: path, fill: false, stroke: true }] },
        });
    }
    const { byId, thumbnailObserver } = await openEditor(t, [data], { observeThumbnails: true });
    const canvas = byId('canvas');
    const [first, second] = byId('thumbnails').children;

    function check(container, data, viewBox) {
        const svg = container.querySelector('svg.shape-drawing');
        const outline = svg.querySelector('svg > path');
        assert.equal(svg.getAttribute('viewBox'), viewBox);
        assert.equal(svg.parentElement.style.transform, 'rotate(30deg) scale(-1, -1)');
        assert.equal(outline.getAttribute('d'), data);
        assert.equal(outline.getAttribute('fill'), 'none');
        assert.equal(outline.getAttribute('stroke'), '#123456');
        assert.equal(outline.getAttribute('stroke-dasharray'), '8 6');
        const [head, tail] = svg.querySelectorAll('marker');
        assert.equal(outline.getAttribute('marker-start'), `url(#${head.id})`);
        assert.equal(outline.getAttribute('marker-end'), `url(#${tail.id})`);
        assert.equal(head.getAttribute('orient'), 'auto-start-reverse');
        assert.equal(tail.getAttribute('orient'), 'auto-start-reverse');
        assert.equal(head.firstElementChild.getAttribute('fill'), '#123456');
        assert.equal(head.firstElementChild.getAttribute('stroke'), 'none');
        assert.equal(tail.getAttribute('overflow'), 'visible');
        assert.equal(tail.firstElementChild.getAttribute('fill'), 'none');
        assert.equal(tail.firstElementChild.getAttribute('stroke'), '#123456');
        return head.id;
    }

    assert.notEqual(check(canvas, bent, '0 0 50 50'), check(first, bent, '0 0 50 50'));
    thumbnailObserver.show(second, true);
    check(second, curved, '0 0 1 50');
    byId('present').click();
    check(canvas, bent, '0 0 50 50');
    second.click();
    check(canvas, curved, '0 0 1 50');
});

test('Slides merges and rebases edits while their thumbnail is offscreen', async t => {
    const remote = revision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide']);
    remote.deck.slides[0].shapes[0].paragraphs[1].format = { italic: true };
    const saved = revision('v3', ['Local title', 'Remote detail', 'Footer', 'Another slide']);
    const savedShape = saved.deck.slides[0].shapes[0];
    savedShape.x = 25;
    savedShape.paragraphs[0].format = { bold: true };
    savedShape.paragraphs[1].format = { italic: true };
    const editor = await openEditor(t, [revision('v1'), conflict, remote, saved], { observeThumbnails: true });
    const { byId, thumbnail, thumbnailObserver: observer } = editor;
    const [first] = byId('thumbnails').children;
    editor.fields()[0].focus();
    byId('bold').click();
    editor.edit(0, 'Local title');
    byId('next').click();
    assert.equal(thumbnail(0), '');

    editor.save();
    await setImmediate();

    const posted = change(0, 'Local title', { bold: true });
    assert.deepEqual(editor.requests, [get, post('v1', posted), get, post('v2', posted)]);
    assert.equal(byId('save-status').textContent, 'Saved');
    assert.deepEqual(editor.values(), ['Another slide']);
    assert.equal(thumbnail(0), '');
    observer.show(first, true);
    assert.equal(thumbnail(0), 'Local titleRemote detailFooter');
    assert.equal(first.querySelector('.shape').style.left, '25%');
    assert.equal(first.querySelectorAll('p')[0].style.fontWeight, '700');
    assert.equal(first.querySelectorAll('p')[1].style.fontStyle, 'italic');
    observer.show(first, false);
    byId('undo').click();
    assert.equal(byId('position').value, 'Slide 1 of 2');
    assert.equal(thumbnail(0), 'TitleRemote detailFooter');
    byId('redo').click();
    assert.equal(thumbnail(0), 'Local titleRemote detailFooter');
});

test('Slides removes thumbnail observations on undo and restores them after page navigation', async t => {
    const editor = await openEditor(t, [revision('v1')], { observeThumbnails: true });
    const { byId, document, thumbnail, thumbnailObserver: observer } = editor;
    const rail = byId('thumbnails');
    byId('new-slide').click();
    const removed = rail.lastElementChild;
    assert.equal(observer.targets.has(removed), true);
    byId('undo').click();
    assert.equal(observer.targets.has(removed), false);
    observer.show(removed, true);
    assert.equal(removed.querySelectorAll('.shape').length, 0);
    byId('redo').click();
    assert.deepEqual([...observer.targets], [...rail.children]);
    assert.equal(rail.lastElementChild.querySelectorAll('.shape').length, 2);

    const window = document.defaultView;
    const [first] = rail.children;
    window.dispatchEvent(new window.Event('pagehide'));
    assert.equal(observer.targets.size, 0);
    observer.show(first, true);
    assert.equal(thumbnail(0), '');
    window.dispatchEvent(new window.Event('pageshow'));
    assert.deepEqual([...observer.targets], [...rail.children]);
    observer.show(first, true);
    assert.equal(thumbnail(0), 'TitleDetailFooter');
});

test('Slides Find counts literal matches across slides and wraps in both directions', async t => {
    const data = revision('v1', ['A.B and a.b', 'AxB', 'Other text', 'Read-only A.B']);
    data.deck.slides[1].shapes[0].paragraphs[0].readOnly = true;
    const editor = await openEditor(t, [data]);
    const { document, byId, key } = editor;
    const find = byId('find-text');
    const result = () => byId('find-result').textContent;
    const highlighted = () => document.querySelector('#canvas [data-find-match]');
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(1, 3, 'backward');

    assert.equal(key(field, 'f', { ctrlKey: true }), false);
    assert.equal(document.activeElement, find);
    assert.equal(byId('find').getAttribute('aria-expanded'), 'true');
    editor.input('find-text', 'a.b');
    assert.equal(result(), 'Match 1 of 3, slide 1');
    assert.equal(highlighted(), field.parentElement);
    assert.equal(key(find, 'Enter'), false);
    assert.equal(result(), 'Match 2 of 3, slide 1');
    assert.deepEqual([field.selectionStart, field.selectionEnd, field.selectionDirection], [1, 3, 'backward']);
    byId('find-next').click();
    assert.equal(result(), 'Match 3 of 3, slide 2');
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.equal(highlighted().textContent, 'Read-only A.B');

    key(find, 'Enter');
    assert.equal(result(), 'Match 1 of 3, slide 1');
    key(find, 'Enter', { shiftKey: true });
    assert.equal(result(), 'Match 3 of 3, slide 2');
    byId('find-previous').click();
    assert.equal(result(), 'Match 2 of 3, slide 1');
    assert.equal(key(find, 'ArrowRight'), true);

    editor.input('find-text', '[');
    assert.equal(result(), 'No matches');
    assert.equal(highlighted(), null);
    assert.equal(byId('find-next').disabled, true);
    assert.equal(byId('find-previous').disabled, true);
    editor.input('find-text', '');
    assert.equal(result(), '');
    assert.equal(key(find, 'Escape'), false);
    assert.equal(byId('find-bar').hidden, true);
    assert.equal(byId('find').getAttribute('aria-expanded'), 'false');
    assert.equal(document.activeElement, byId('canvas'));
    assert.deepEqual(editor.requests, [get]);
    assert.equal(byId('save-status').textContent, 'Saved');
});

test('Slides Find preserves editing, undo, save and presentation shortcuts', async t => {
    const editor = await openEditor(t, [revision('v1'), revision('v2', ['Route map', 'Detail', 'Footer', 'Another slide'])]);
    const { document, byId, key } = editor;
    const find = byId('find-text');
    const result = () => byId('find-result').textContent;
    editor.edit(0, 'Route map');
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(2, 5);
    assert.equal(key(field, 'f', { metaKey: true }), false);
    editor.input('find-text', 'route');
    assert.equal(result(), 'Match 1 of 1, slide 1');
    key(find, 'Escape');
    assert.equal(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 5]);

    byId('find').click();
    assert.equal(key(find, 'z', { ctrlKey: true }), true);
    assert.equal(key(field, 'z', { ctrlKey: true }), false);
    assert.equal(result(), 'No matches');
    assert.equal(key(field, 'z', { ctrlKey: true, shiftKey: true }), false);
    assert.equal(result(), '1 match');
    key(find, 'Enter');
    assert.equal(result(), 'Match 1 of 1, slide 1');
    find.focus();
    assert.equal(key(find, 's', { ctrlKey: true }), false);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Route map'))]);

    byId('present').click();
    assert.equal(byId('find-bar').hidden, true);
    assert.equal(document.querySelector('[data-find-match]'), null);
    assert.equal(key(byId('canvas'), 'f', { ctrlKey: true }), true);
    assert.equal(byId('find-bar').hidden, true);
    assert.equal(key(byId('canvas'), 'ArrowRight'), false);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.equal(key(byId('canvas'), 'Escape'), false);
    assert.equal(document.body.classList.contains('presenting'), false);
});

test('Slides Find refreshes its count when a peer changes the deck', async t => {
    const remote = presenceRevision('v2', ['Route map', 'Detail', 'Footer', 'Route notes']);
    const editor = await openEditor(t, [presenceRevision('v1'), remote], { collaboration: true });
    const { document, byId, key } = editor;
    byId('find').click();
    editor.input('find-text', 'route');
    assert.equal(byId('find-result').textContent, 'No matches');

    await editor.advance(5000, 'v2');
    assert.equal(byId('find-result').textContent, '2 matches');
    assert.equal(document.activeElement, byId('find-text'));
    assert.equal(key(byId('find-text'), 'Enter'), false);
    assert.equal(byId('find-result').textContent, 'Match 1 of 2, slide 1');
    assert.equal(document.querySelector('[data-find-match] textarea').value, 'Route map');
    assert.deepEqual(editor.requests, [get, get]);
});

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
    const editor = await openEditor(t, [identifiedRevision('v1'), remote], {
        collaboration: true, observeThumbnails: true,
    });
    editor.byId('next').click();
    const rail = editor.byId('thumbnails');
    const [oldFirst] = rail.children;
    oldFirst.focus();

    await editor.advance(5000, 'v2');

    assert.equal(editor.byId('position').value, 'Slide 1 of 3');
    assert.equal(rail.children[0].getAttribute('aria-current'), 'true');
    assert.equal(editor.document.activeElement, rail.children[2]);
    assert.equal(editor.thumbnail(0), 'Second slide');
    assert.equal(editor.thumbnail(2), '');
    assert.deepEqual([...editor.thumbnailObserver.targets], [...rail.children]);
    editor.thumbnailObserver.show(oldFirst, true);
    assert.equal(oldFirst.querySelectorAll('.shape').length, 0);
    editor.thumbnailObserver.show(rail.children[2], true);
    assert.equal(editor.thumbnail(2), 'First slide');
});

test('Slides labels every sectioned thumbnail and updates membership after a move', async t => {
    const original = identifiedRevision('v1');
    original.deck.slides[0].sectionName = '<Opening>';
    original.deck.slides[1].sectionName = 'Review';
    const moved = identifiedRevision('v2', [secondSlide, firstSlide, thirdSlide]);
    moved.deck.slides[0].sectionName = moved.deck.slides[1].sectionName = 'Review';
    const editor = await openEditor(t, [original, moved], { collaboration: true, observeThumbnails: true });
    const rail = editor.byId('thumbnails');
    const [first, second, third] = rail.children;
    assert.equal(first.getAttribute('aria-label'), 'Slide 1');
    assert.equal(first.getAttribute('aria-description'), 'Section: <Opening>');
    assert.equal(first.querySelector('.thumbnail-section').textContent, '<Opening>');
    assert.equal(second.querySelector('.thumbnail-section').textContent, 'Review');
    assert.equal(third.querySelector('.thumbnail-section'), null);
    assert.equal(editor.thumbnail(1), '');

    editor.controlValue('slide-actions', 'later');
    await setImmediate();

    const [previous, selected, next] = rail.children;
    assert.equal(rail.children.length, 3);
    assert.equal(selected.getAttribute('aria-current'), 'true');
    assert.equal(selected.getAttribute('aria-description'), 'Section: Review');
    assert.equal(selected.querySelector('.thumbnail-section').textContent, 'Review');
    assert.equal(editor.thumbnail(1), 'First slide');
    selected.focus();
    editor.key(selected, 'ArrowRight');
    assert.equal(editor.document.activeElement, next);
    assert.equal(next.getAttribute('aria-current'), 'true');
    assert.equal(previous.getAttribute('aria-current'), null);
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideMove', 0, { target: 1 })]);
});

test('Slides keeps navigation and paragraph editing available with read-only slide management', async t => {
    const data = identifiedRevision('v1');
    data.deck.slideManagementReadOnly = true;
    const saved = identifiedRevision('v2', [[256, 'Updated title'], secondSlide, thirdSlide]);
    saved.deck.slideManagementReadOnly = true;
    const editor = await openEditor(t, [data, saved], { collaboration: true });
    const rail = editor.byId('thumbnails');
    assert.equal(editor.byId('new-slide').disabled, true);
    assert.equal(editor.byId('slide-actions').disabled, true);
    assert.equal(rail.children.length, 3);
    assert.equal(rail.querySelector('.thumbnail-section'), null);
    editor.byId('next').click();
    assert.deepEqual(editor.values(), ['Second slide']);
    rail.firstElementChild.click();
    editor.edit(0, 'Updated title');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Updated title'))]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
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

test('Slides merges grouped text and formatting by shape ID and preserves undo and redo', async t => {
    const remote = groupedRevision('v2', ['Title', 'Peer detail', 'Footer', 'Another slide']);
    const saved = groupedRevision('v3', ['Group heading', 'Peer detail', 'Footer', 'Another slide']);
    saved.deck.slides[0].shapes[0].paragraphs[0].format = { italic: true };
    const editor = await openEditor(t, [groupedRevision('v1'), conflict, remote, saved]);
    const [field] = editor.fields();
    const box = field.closest('.shape');
    assert.ok(box.matches('.grouped.editable'));
    assert.equal(box.style.transform, 'matrix(0, 2, -1, 0, 0, 0)');
    editor.edit(0, 'Group heading');
    field.focus();
    assert.equal(editor.key(field, 'i', { ctrlKey: true }), false);
    editor.save();
    await setImmediate();

    const draft = groupedChange(0, 'Group heading', { italic: true });
    assert.deepEqual(editor.requests, [get, post('v1', draft), get, post('v2', draft)]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    assert.equal(editor.document.activeElement, field);
    assert.equal(box.style.transform, 'matrix(0, 2, -1, 0, 0, 0)');
    assert.deepEqual(editor.values(), ['Group heading', 'Peer detail', 'Footer', 'Outside the group']);

    const undo = editor.byId('undo');
    const redo = editor.byId('redo');
    undo.click();
    assert.equal(field.parentElement.style.fontStyle, 'normal');
    undo.click();
    assert.equal(field.value, 'Title');
    redo.click();
    redo.click();
    assert.equal(field.parentElement.style.fontStyle, 'italic');
    assert.equal(field.value, 'Group heading');
    assert.equal(editor.fields()[1].value, 'Peer detail');
});

for (const [label, modify] of [
    ['a reparented shape with identical geometry', shapes => { shapes[0].groupPath = [9, 11]; }],
    ['a reparented ancestor with identical geometry', shapes => { shapes[0].groupPath = [8, 10]; }],
    ['missing group ancestry', shapes => { delete shapes[0].groupPath; }],
    ['a duplicate shape ID', shapes => { shapes[1].id = shapes[0].id; }],
    ['a newly locked paragraph', shapes => { shapes[0].paragraphs[0].readOnly = true; }],
]) {
    test(`Slides refuses a grouped edit retry for ${label}`, async t => {
        const fresh = groupedRevision('v2');
        modify(fresh.deck.slides[0].shapes);
        const editor = await openEditor(t, [groupedRevision('v1'), conflict, fresh]);
        editor.edit(0, 'Local group heading');
        editor.save();
        await setImmediate();

        assert.deepEqual(editor.requests, [get, post('v1', groupedChange(0, 'Local group heading')), get]);
        assert.equal(editor.values()[0], 'Local group heading');
        assert.equal(editor.byId('save-status').textContent, 'Reload required');
    });
}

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

test('Slides saves pending text before arranging a native object and retains paragraph Undo', async t => {
    const saved = identifiedRevision('v2', [[256, 'Local title'], secondSlide, thirdSlide]);
    const arranged = identifiedRevision('v3', [[256, 'Local title'], secondSlide, thirdSlide]);
    let finishTextSave;
    const textSave = new Promise(resolve => { finishTextSave = resolve; });
    const editor = await openEditor(t, [identifiedRevision('v1'), () => textSave, arranged], { collaboration: true });
    editor.edit(0, 'Local title');
    editor.controlValue('object-actions', 'bringForward');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title'))]);
    assert.equal(editor.fields()[0].readOnly, true);
    assert.equal(editor.byId('slide-actions').disabled, true);
    editor.key(editor.document.querySelector('#canvas .shape'), 'Delete');
    finishTextSave(Response.json(saved));
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'bringForward', 0, { shape: 1 })]);
    assert.equal(editor.fields()[0].readOnly, false);
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
});

test('Slides saves reconciled text but requires review before applying a queued structural command', async t => {
    const remote = revision('v2', ['Title', 'Peer detail', 'Footer', 'Another slide']);
    const saved = revision('v3', ['Local title', 'Peer detail', 'Footer', 'Another slide']);
    const editor = await openEditor(t, [revision('v1'), conflict, remote, saved,
        revision('v4', ['Local title', 'Peer detail', 'Footer', 'Another slide'])]);
    editor.edit(0, 'Local title');
    editor.controlValue('object-actions', 'sendToBack');
    await setImmediate();
    const posted = change(0, 'Local title');
    assert.deepEqual(editor.requests, [get, post('v1', posted), get, post('v2', posted)]);
    assert.deepEqual(editor.values(), ['Local title', 'Peer detail', 'Footer']);
    assert.match(editor.byId('message').textContent, /Review the current slide/);

    editor.controlValue('object-actions', 'sendToBack');
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), postEdit('v3', 'sendToBack', 0, { shape: 1 }));
});

test('Slides drags and resizes in slide points and cancels a pointer gesture', async t => {
    const moved = revision('v2');
    const resized = revision('v3');
    Object.assign(moved.deck.slides[0].shapes[0], { x: 10, y: 5 });
    Object.assign(resized.deck.slides[0].shapes[0], { x: 10, y: 5, width: 60 });
    const editor = await openEditor(t, [revision('v1'), moved, resized]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const window = editor.document.defaultView;
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new window.PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true,
    }));

    pointer(canvas.querySelector('.shape'), 'pointerdown', 5, 5);
    assert.equal(canvas.querySelectorAll('.object-handle').length, 9);
    pointer(canvas, 'pointermove', 25, 15);
    assert.equal(canvas.querySelector('.shape').style.left, '10%');
    pointer(canvas, 'pointercancel', 25, 15);
    assert.equal(canvas.querySelector('.shape').style.left, '0%');
    assert.deepEqual(editor.requests, [get]);

    pointer(canvas.querySelector('.shape'), 'pointerdown', 5, 5);
    pointer(canvas, 'pointerup', 25, 15);
    await setImmediate();
    pointer(canvas.querySelector('[data-handle="e"]'), 'pointerdown', 120, 45);
    pointer(canvas, 'pointerup', 140, 45);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'transform', 0, { shape: 1, x: 10, y: 5 }),
        postEdit('v2', 'transform', 0, { shape: 1, width: 60 })]);
    assert.equal(canvas.querySelector('.shape').style.width, '60%');
    assert.equal(editor.document.activeElement.dataset.handle, 'e');
});

test('Slides moves and resizes a nested object in the displayed coordinate system', async t => {
    const data = groupedRevision('v1');
    const grouped = data.deck.slides[0].shapes[0];
    Object.assign(grouped, { x: 70, y: 10, groupTransform: { canMove: true, canResize: true } });
    const moved = groupedRevision('v2');
    Object.assign(moved.deck.slides[0].shapes[0], grouped, { x: 80, y: 20 });
    const resized = groupedRevision('v3');
    Object.assign(resized.deck.slides[0].shapes[0], grouped, { x: 80, y: 30, width: 45 });
    const editor = await openEditor(t, [data, moved, resized]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const { PointerEvent } = editor.document.defaultView;
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true,
    }));

    pointer(canvas.querySelector('.grouped'), 'pointerdown', 80, 70);
    const frame = canvas.querySelector('.object-frame');
    assert.equal(frame.style.transform, 'matrix(0, 2, -1, 0, 0, 0)');
    assert.equal(frame.style.transformOrigin, '0 0');
    assert.equal(editor.byId('object-actions').disabled, true);
    pointer(canvas, 'pointerup', 100, 90);
    await setImmediate();
    pointer(canvas.querySelector('[data-handle="w"]'), 'pointerdown', 80, 70);
    pointer(canvas, 'pointerup', 80, 90);
    await setImmediate();

    assert.deepEqual(editor.requests, [get, postEdit('v1', 'transform', 0, { shape: 12, x: 80, y: 20 }),
        postEdit('v2', 'transform', 0, { shape: 12, width: 45, y: 30 })]);
    assert.equal(editor.document.activeElement.dataset.handle, 'w');
    editor.key(editor.document.activeElement, 'Delete');
    assert.equal(editor.requests.length, 3);
});

test('Slides clicking a focused text area restores its object handles without moving the caret', async t => {
    const editor = await openEditor(t, [revision('v1')]);
    const canvas = editor.byId('canvas');
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(2, 4);
    canvas.click();
    assert.equal(canvas.querySelector('.object-frame'), null);
    assert.equal(editor.document.activeElement, field);

    field.click();
    assert.ok(canvas.querySelector('[aria-label="Move selected object"]'));
    assert.equal(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 4]);
    assert.equal(editor.byId('bold').disabled, false);

    const window = editor.document.defaultView;
    field.dispatchEvent(new window.PointerEvent('pointerdown', { bubbles: true }));
    canvas.dispatchEvent(new window.MouseEvent('click', { bubbles: true, detail: 1 }));
    assert.ok(canvas.querySelector('.object-frame'));
    canvas.dispatchEvent(new window.PointerEvent('pointerdown', { bubbles: true }));
    canvas.dispatchEvent(new window.MouseEvent('click', { bubbles: true, detail: 1 }));
    assert.equal(canvas.querySelector('.object-frame'), null);
});

test('Slides inserts after the current slide, moves to the final index and preserves the slide on a delete conflict', async t => {
    const inserted = [259, 'Inserted slide'];
    const editor = await openEditor(t, [identifiedRevision('v1'),
        identifiedRevision('v2', [firstSlide, inserted, secondSlide, thirdSlide]),
        identifiedRevision('v3', [firstSlide, secondSlide, inserted, thirdSlide]), conflict], { collaboration: true });
    editor.controlValue('slide-actions', 'slideInsert');
    await setImmediate();
    assert.deepEqual(editor.values(), ['Inserted slide']);
    editor.controlValue('slide-actions', 'later');
    await setImmediate();
    assert.equal(editor.byId('position').value, 'Slide 3 of 4');
    editor.controlValue('slide-actions', 'slideDelete');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 0), postEdit('v2', 'slideMove', 1, { target: 2 }),
        postEdit('v3', 'slideDelete', 2)]);
    assert.deepEqual(editor.values(), ['Inserted slide']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.equal(editor.byId('slide-actions').disabled, true);
});

test('Slides renders spanned native table cells and posts logical cell and axis addresses', async t => {
    const data = revision('v1');
    const cell = (column, text, extra) => ({ column, rowSpan: 1, colSpan: 1, text,
        fill: '#123456', border: '#AABBCC', ...extra });
    data.deck.slides[0].shapes.push({
        ...shape([]), id: 8, table: { canEdit: true, columns: [22, 38], rows: [
            { height: 10, cells: [cell(0, 'Merged', { rowSpan: 2 }), cell(1, 'Upper')] },
            { height: 18, cells: [cell(1, 'Lower')] },
        ] },
    });
    const resized = structuredClone(data);
    resized.version = 'v3';
    resized.csrfToken = 'token-v3';
    resized.deck.slides[0].shapes[1].table.rows[1].height = 25;
    const editor = await openEditor(t, [data, { ...data, version: 'v2', csrfToken: 'token-v2' }, resized]);
    const canvas = editor.byId('canvas');
    const cells = canvas.querySelectorAll('td');
    assert.equal(cells.length, 3);
    assert.equal(cells[0].rowSpan, 2);
    assert.equal(cells[0].style.backgroundColor, 'rgb(18, 52, 86)');
    assert.equal(cells[2].dataset.column, '1');
    cells[0].click();
    assert.equal(canvas.querySelectorAll('.object-handle').length, 1);
    editor.controlValue('table-actions', 'rowAfter');
    await setImmediate();
    canvas.querySelector('td[data-row="1"]').click();
    editor.controlValue('table-height', '25');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableInsertRow', 0, { shape: 8, row: 2 }),
        postEdit('v2', 'tableRowHeight', 0, { shape: 8, row: 1, height: 25 })]);
    assert.equal(editor.byId('table-position').textContent, 'Row 2, column 2');
});

test('Slides edits cells of a nested table while hiding unavailable object commands', async t => {
    const data = groupedRevision('v1');
    const grouped = data.deck.slides[0].shapes[0];
    grouped.paragraphs = [];
    grouped.table = { canEdit: true, columns: [50], rows: [
        { height: 25, cells: [{ column: 0, rowSpan: 1, colSpan: 1, text: 'Before' }] },
    ] };
    const locked = structuredClone(grouped);
    locked.id = 13;
    locked.table.canEdit = false;
    data.deck.slides[0].shapes.push(locked);
    const editor = await openEditor(t, [data, { ...data, version: 'v2', csrfToken: 'token-v2' }]);
    const canvas = editor.byId('canvas');
    assert.equal(canvas.querySelectorAll('.grouped td').length, 2);
    const cell = canvas.querySelector('.grouped td[data-row]');
    assert.equal(canvas.querySelectorAll('.grouped td[data-row]').length, 1);
    cell.click();
    assert.equal(editor.byId('table-tools').hidden, false);
    assert.equal(editor.byId('object-actions').disabled, true);
    assert.equal(canvas.querySelectorAll('.object-handle').length, 0);
    editor.controlValue('table-width', '60');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 12, column: 0, width: 60 })]);
    assert.equal(editor.byId('table-position').textContent, 'Row 1, column 1');
    assert.equal(canvas.querySelector('td[data-cell-selected]').dataset.row, '0');
});

test('Slides renders table heading styles, bands and direct overrides', async t => {
    const data = revision('v1');
    const cell = (text, fill, extra) => ({ column: 0, rowSpan: 1, colSpan: 1, text, fill, ...extra });
    data.deck.slides[0].shapes.push({
        ...shape([]), id: 8, table: { canEdit: true, columns: [50], rows: [
            { height: 15, cells: [cell('Plain\nHeading', '#204060', {
                textColor: '#faf1e8', bold: true, borderColors: ['#345678', '#00000000', '#faf1e8', '#faf1e8'],
                textRuns: [{ start: 0, length: 5, bold: false, color: '#010203' }],
            })] },
            { height: 15, cells: [cell('Body', '#a6b3bf', { textColor: '#172635' })] },
            { height: 15, cells: [cell('Clear', '#00000000')] },
        ] },
    });
    const editor = await openEditor(t, [data]);
    const [header, band, clear] = editor.byId('canvas').querySelectorAll('td');
    assert.equal(header.style.backgroundColor, 'rgb(32, 64, 96)');
    assert.equal(header.style.borderLeftColor, 'rgb(52, 86, 120)');
    assert.equal(header.style.borderRightColor, 'rgba(0, 0, 0, 0)');
    assert.equal(header.firstChild.style.color, 'rgb(250, 241, 232)');
    assert.equal(header.firstChild.style.fontWeight, '700');
    const override = header.querySelector('span');
    assert.equal(override.textContent, 'Plain');
    assert.equal(override.style.color, 'rgb(1, 2, 3)');
    assert.equal(override.style.fontWeight, '400');
    assert.equal(header.textContent, 'Plain\nHeading');
    assert.equal(band.style.backgroundColor, 'rgb(166, 179, 191)');
    assert.equal(clear.style.backgroundColor, 'rgba(0, 0, 0, 0)');
    assert.equal(editor.byId('unsupported').hidden, true);
});

test('Slides sends applicable shape fields and raw picture data through the same revision path', async t => {
    const drawn = revision('v2');
    const pictured = revision('v3');
    const inserted = { ...shape(['Callout']), id: 9 };
    drawn.deck.slides[0].shapes.push(inserted);
    pictured.deck.slides[0].shapes.push(inserted, { ...shape([]), id: 10, drawing: { image: 0 } });
    const picture = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jPscAAAAASUVORK5CYII=';
    pictured.deck.images = ['data:image/png;base64,' + picture];
    const editor = await openEditor(t, [revision('v1'), drawn, pictured]);
    editor.byId('insert-shape').click();
    editor.controlValue('shape-type', 'ellipse');
    editor.byId('shape-text').value = 'Callout';
    editor.byId('shape-fill').value = '#123abc';
    editor.byId('shape-dialog').querySelector('[value="apply"]').click();
    await setImmediate();
    assert.equal(editor.byId('shape-dialog').open, false);
    assert.equal(editor.document.querySelector('#canvas [data-selected]').getAttribute('aria-label'), 'Shape 2');

    const window = editor.document.defaultView;
    editor.byId('insert-image').click();
    const input = editor.byId('image-file');
    Object.defineProperty(input, 'files', {
        value: [new window.File([Buffer.from(picture, 'base64')], 'picture.png', { type: 'image/png' })],
    });
    input.dispatchEvent(new window.Event('change', { bubbles: true }));
    for (let i = 0; i < 8 && editor.requests.length < 3; i++) await setImmediate();
    await setImmediate();

    assert.deepEqual(editor.requests, [get,
        postEdit('v1', 'insertShape', 0, { type: 'ellipse', text: 'Callout', color: '#123ABC' }),
        postEdit('v2', 'insertImage', 0, { data: picture })]);
    assert.equal(editor.byId('canvas').querySelector('[data-selected] img').src, pictured.deck.images[0]);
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
