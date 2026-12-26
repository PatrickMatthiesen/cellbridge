import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, sessionScript, iconsScript, toolbarScript, colorsScript, chartScript, menuScript, slidesScript] = await Promise.all(
    ['Slides.html', 'editor-session.js', 'editor-icons.js', 'editor-toolbar.js', 'editor-colors.js', 'workbook-charts.js', 'editor-menu.js', 'slides.js']
        .map(readAsset));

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
const proof = data => ({ ...data, history: 'proof-' + data.version });
const chained = request => ({ ...request, body: proof(request.body) });
const restore = (version, target = version) => ({
    method: 'POST', token: 'token-' + version, body: proof({ version, restore: 'proof-' + target }),
});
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

function withAppendedSlide(data, shapes = [placeholderShape(-1), placeholderShape(-2)]) {
    data.deck.slides.push({ slideId: 259, shapes, hasUnsupportedContent: false });
    return proof(data);
}

async function openEditor(t, responders, {
    collaboration = false, observeThumbnails = false, onObserveResize, confirm = () => assert.fail('Unexpected deletion prompt'), status = 'Saved',
} = {}) {
    const { window } = new JSDOM(markup.replace('{{apiUrl}}', '/api/slides'), {
        url: 'https://cellbridge.test/slides', runScripts: 'outside-only', pretendToBeVisual: collaboration,
    });
    const unexpected = [];
    closeAfterTest(t, window, unexpected);
    if (collaboration) {
        t.mock.timers.enable({ apis: ['setTimeout', 'setInterval'] });
        Object.assign(window, { setTimeout, clearTimeout, setInterval, clearInterval });
    }
    const { document } = window;
    window.confirm = confirm;
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.Element.prototype.getClientRects = function () {
        if (!this.isConnected || this.closest('[hidden], [inert]')) return [];
        return [new window.DOMRect(0, 0, 32, 32)];
    };
    const byId = id => document.getElementById(id);
    // jsdom exposes the dialog element but does not implement its modal methods.
    window.HTMLDialogElement.prototype.showModal ??= function () { this.open = true; };
    window.HTMLDialogElement.prototype.close ??= function () {
        this.open = false;
        this.dispatchEvent(new window.Event('close'));
    };
    if (onObserveResize) {
        window.ResizeObserver = class {
            constructor(callback) { this.callback = callback; }
            observe(target) { onObserveResize(target, this.callback); }
        };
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
    window.eval(iconsScript);
    window.eval(toolbarScript);
    window.eval(colorsScript);
    window.eval(chartScript);
    window.eval(menuScript);
    window.eval(slidesScript);
    await setImmediate();
    assert.equal(byId('save-status').textContent, status, byId('message').textContent);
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
        openTableTools() {
            const button = byId('table-tools-button');
            if (button.disabled) return false;
            window.CellBridgeRibbon.select('Table');
            if (byId('table-tools').hidden) button.click();
            return !byId('table-tools').hidden;
        },
        tableCommand(kind) {
            const button = byId('table-tools').querySelector(`[data-table-command="${kind}"]`);
            if (!this.openTableTools() || button.disabled) return false;
            button.focus();
            button.click();
            return true;
        },
        menuAction(id, label) {
            const trigger = byId(id);
            if (trigger.disabled) return false;
            trigger.click();
            const menu = openSlideMenu(document);
            if (!menu) return false;
            const item = slideMenuItems(document).get(label);
            assert.ok(item, `Missing menu item "${label}" for #${id}`);
            item.click();
            return true;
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

function assertThumbnailLabel(button, number, section) {
    const [label, preview, sectionLabel] = button.children;
    assert.equal(button.hasAttribute('aria-label'), false);
    assert.equal(button.hasAttribute('aria-description'), false);
    assert.equal(label.className, 'thumbnail-number');
    assert.equal(label.querySelector('.thumbnail-number-prefix').textContent, 'Slide ');
    assert.equal(label.lastChild.nodeValue, `${number} `);
    assert.equal(preview.className, 'slide');
    assert.equal(preview.getAttribute('aria-hidden'), 'true');
    assert.equal(sectionLabel?.className, section === undefined ? undefined : 'thumbnail-section');
    assert.equal(sectionLabel?.textContent, section);
}

function notesRevision(version, first = 'Internal agenda', second = '') {
    const data = identifiedRevision(version, [firstSlide, secondSlide]);
    delete data.presenceScope;
    data.deck.slides[0].notes = { text: first };
    data.deck.slides[1].notes = { text: second };
    return data;
}

function slideCommands(document) {
    const detail = { origin: document.activeElement, items: [], suggested: [] };
    document.dispatchEvent(new document.defaultView.CustomEvent('editorcommands', { detail }));
    assert.equal(new Set(detail.items.map(item => item.id)).size, detail.items.length);
    return { ...detail, command: id => detail.items.find(item => item.id === id),
        destinations: detail.items.filter(item => item.navigate) };
}

test('Slides prints each slide from the current deck without notes, edit controls or selection changes', async t => {
    const data = notesRevision('v1', 'Keep these notes private');
    data.deck.slides[1].background = '#fedcba';
    const editor = await openEditor(t, [data]);
    const { document, byId, requests } = editor;
    const window = document.defaultView;
    const field = editor.fields()[0];
    editor.edit(0, 'Updated title');
    field.focus();
    const output = byId('print-slides');
    window.print = () => window.dispatchEvent(new window.Event('beforeprint'));
    byId('print').click();
    assert.equal(output.children.length, 2);
    assert.equal(output.children[0].textContent, 'Updated title');
    assert.equal(output.children[1].textContent, secondSlide[1]);
    assert.equal(output.children[1].firstElementChild.style.backgroundColor, 'rgb(254, 220, 186)');
    assert.equal(output.querySelector('button, input, textarea, .selectable, .object-frame'), null);
    window.dispatchEvent(new window.Event('afterprint'));
    assert.equal(output.children.length, 0);
    assert.equal(document.activeElement, field);
    assert.equal(byId('position').value, 'Slide 1 of 2');
    assert.deepEqual(requests, [get]);
});

test('Slides returns to the initiating Slide Show command and can hide and restore thumbnails', async t => {
    const { document, byId, key } = await openEditor(t, [revision('v1')]);
    const ribbon = document.defaultView.CellBridgeRibbon;
    ribbon.select('View');
    byId('thumbnails-toggle').click();
    assert.equal(byId('thumbnails').hidden, true);
    assert.equal(byId('thumbnails-toggle').getAttribute('aria-pressed'), 'false');
    byId('next').click();
    ribbon.select('Slide Show');
    const current = document.querySelector('[data-command-ref="present"]');
    current.focus();
    current.click();
    assert.equal(byId('position').value, 'Slide 2 of 2');
    key(byId('canvas'), 'Escape');
    assert.equal(document.activeElement, current);
    byId('present-first').click();
    assert.equal(byId('position').value, 'Slide 1 of 2');
    byId('exit').click();
    assert.equal(document.activeElement, byId('present-first'));
    ribbon.select('View');
    byId('thumbnails-toggle').click();
    assert.equal(byId('thumbnails').hidden, false);
    assert.equal(byId('thumbnails-toggle').getAttribute('aria-pressed'), 'true');
});

test('Slides palette navigates by number, live title and section without losing text or notes', async t => {
    const data = notesRevision('v1');
    data.deck.slides[0].shapes.unshift({ ...shape(['Body before title']), id: 2 });
    data.deck.slides[0].shapes[1].placeholder = 'Title';
    data.deck.slides[1].sectionName = 'Forecast';
    const editor = await openEditor(t, [data], { observeThumbnails: true });
    const { document, byId } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'Private draft');
    editor.edit(1, 'Updated title');
    const field = editor.fields()[1];
    field.focus();
    field.setSelectionRange(2, 5);
    const { destinations, suggested, command } = slideCommands(document);
    assert.deepEqual(destinations.map(item => item.label), ['Slide 1 · Updated title', 'Slide 2 · Second slide']);
    assert.equal(destinations[1].description, 'Forecast');
    assert.match(destinations[1].aliases, /section Forecast/);
    assert.ok(suggested.includes('bold'));
    assert.equal(command('copy-object'), undefined, 'Title placeholders cannot be copied.');
    destinations[0].run();
    assert.equal(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 5]);
    destinations[1].run();
    assert.equal(document.activeElement, byId('thumbnails').children[1]);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.equal(byId('notes-text').value, '');
    destinations[0].run();
    assert.equal(editor.fields()[1].value, 'Updated title');
    assert.equal(byId('notes-text').value, 'Private draft');
    editor.fields()[0].focus();
    assert.match(slideCommands(document).command('copy-object').reason, /Save pending edits/);
    assert.equal(byId('save-status').textContent, 'Unsaved changes');
    assert.deepEqual(editor.requests, [get]);
});

test('Slides palette keeps navigation available in read-only presentations', async t => {
    const data = notesRevision('v1');
    data.canEdit = false;
    data.deck.slides[1].shapes = [];
    const { document, byId, requests } = await openEditor(t, [data], { status: 'Read-only' });
    const { items, destinations, reason, suggested } = slideCommands(document);
    assert.deepEqual(items, destinations);
    assert.ok(suggested.includes(byId('notes-toggle')));
    assert.match(reason(byId('change-slide-layout')), /read-only/);
    assert.equal(destinations[1].label, 'Slide 2');
    destinations[1].run();
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.deepEqual(requests, [get]);
});

test('Slides palette offers only applicable layouts and uses the selected slide for edits', async t => {
    const initial = identifiedRevision('v1');
    initial.deck.slides[1].canChangeLayout = true;
    const { document, byId, requests } = await openEditor(t, [initial, proof(identifiedRevision('v2'))],
        { collaboration: true });
    const first = slideCommands(document);
    assert.ok(first.suggested.includes(byId('duplicate-slide')));
    assert.equal(first.command('delete-slide').disabled, false);
    assert.equal(first.command('change-layout-titleContent'), undefined);
    assert.match(first.reason(byId('change-slide-layout')), /PowerPoint/);
    first.destinations[1].run();
    first.command('insert-layout-titleContent').run();
    first.command('delete-slide').run();
    assert.deepEqual(requests, [get]);
    slideCommands(document).command('change-layout-titleContent').run();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'slideLayout', 1, { type: 'titleContent' })]);
});

test('Slides palette suggests table tools and explains unavailable cell actions', async t => {
    const { document, byId, requests } = await openEditor(t, [sizedTable('v1')]);
    assert.match(slideCommands(document).reason(byId('table-edit-cell')), /Select an editable table cell/);
    byId('canvas').querySelector('td[data-column="1"][data-row="1"]').click();
    const { suggested, items, reason } = slideCommands(document);
    assert.ok(suggested.includes(byId('table-edit-cell')));
    assert.ok(!items.some(item => item.label === 'Edit cell'));
    assert.match(reason(document.querySelector('[data-table-command="tableMerge"]')), /at least two cells/);
    byId('table-edit-cell').click();
    assert.equal(byId('cell-text').value, 'Last');
    assert.deepEqual(requests, [get]);
});

test('Slides palette switches from object size and text to alignment on multiple selection', async t => {
    const positions = [{ shape: 1, x: 10, y: 20 }, { shape: 8, x: 10, y: 36 }];
    const editor = await openEditor(t, [multiObjectRevision('v1'), proof(multiObjectRevision('v2', ...positions))]);
    const { document, byId, requests } = editor;
    const [first, second] = byId('canvas').querySelectorAll('.selectable');
    first.focus();
    const single = slideCommands(document);
    assert.equal(document.defaultView.CellBridgeRibbon.commands.get('object-bounds').execute(), true);
    const dialog = byId('object-bounds-dialog');
    assert.ok(dialog.open);
    assert.equal(document.activeElement, dialog.querySelector('input:enabled'));
    dialog.close();
    assert.equal(document.activeElement, first);
    single.command('edit-object-text').run();
    assert.equal(document.activeElement, editor.fields()[0]);
    objectClick(second, { shiftKey: true });
    const multiple = slideCommands(document);
    assert.equal(document.defaultView.CellBridgeRibbon.commands.get('object-bounds').isDisabled(), true);
    assert.ok(multiple.suggested.includes('align-left'));
    multiple.command('align-left').run();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'moveObjects', 0, { positions })]);
});

test('Slides notes show for the selected slide and stay private in presentation mode', async t => {
    const privateText = '<b>Internal agenda</b>';
    const editor = await openEditor(t, [notesRevision('v1', privateText)]);
    const { byId, document } = editor;
    const toggle = byId('notes-toggle');
    const pane = byId('notes-pane');
    assert.equal(pane.hidden, true);

    toggle.click();
    const first = byId('notes-text');
    assert.equal(toggle.getAttribute('aria-expanded'), 'true');
    assert.equal(document.activeElement, first);
    assert.equal(first.value, privateText);
    assert.equal(pane.querySelector('b'), null);
    assert.equal(editor.key(first, 'Enter'), true);

    byId('next').click();
    const second = byId('notes-text');
    assert.notEqual(first, second);
    assert.equal(second.value, '');
    assert.equal(second.readOnly, false);
    assert.equal(byId('notes-heading').textContent, 'Speaker notes for slide 2');
    byId('previous').click();

    byId('present').click();
    assert.equal(pane.hidden, true);
    assert.equal(toggle.hidden, true);
    assert.equal(toggle.getAttribute('aria-expanded'), 'false');
    assert.doesNotMatch(byId('canvas').textContent, /Internal agenda/);
    assert.doesNotMatch(byId('thumbnails').textContent, /Internal agenda/);
    byId('exit').click();
    assert.equal(pane.hidden, false);
    assert.equal(byId('notes-text').value, privateText);
    editor.key(byId('notes-text'), 'Escape');
    assert.equal(pane.hidden, true);
    assert.equal(document.activeElement, toggle);
    assert.deepEqual(editor.requests, [get]);
});

test('Slides autosaves canvas text and speaker notes on successive revisions', async t => {
    const savedCanvas = notesRevision('v2');
    savedCanvas.deck.slides[0].shapes[0].paragraphs[0].text = 'Updated canvas text';
    const savedNotes = notesRevision('v3', '');
    savedNotes.deck.slides[0].shapes[0].paragraphs[0].text = 'Updated canvas text';
    const editor = await openEditor(t, [notesRevision('v1'), savedCanvas, proof(savedNotes),
        proof({ ...savedCanvas, version: 'v4' })], { collaboration: true });
    const { byId } = editor;
    byId('notes-toggle').click();
    const field = editor.fields()[0];
    editor.edit(0, 'Updated canvas text');
    editor.input('notes-text', '');
    assert.equal(byId('save-status').textContent, 'Unsaved changes');

    await editor.advance(1500);
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Updated canvas text'))]);
    await editor.advance(1500);
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Updated canvas text')),
        postEdit('v2', 'slideNotes', 0, { slideId: 256, text: '' })]);
    assert.equal(byId('notes-text').value, '');
    assert.equal(byId('save-status').textContent, 'Autosaved');
    assert.equal(editor.fields()[0], field);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v3'));
    assert.equal(byId('notes-text').value, 'Internal agenda');
    byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
});

test('Slides queues text typed during a notes save above the saved notes and leaves drafts alone', async t => {
    const pending = Promise.withResolvers();
    const text = notesRevision('v3', 'Cue');
    text.deck.slides[0].shapes[0].paragraphs[0].text = 'Changed while saving';
    const editor = await openEditor(t, [notesRevision('v1'), () => pending.promise, proof(text),
        proof(notesRevision('v4', 'Cue')), proof(notesRevision('v5')), proof(notesRevision('v6', 'Cue'))]);
    const { byId } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'Cue');
    editor.save();
    await setImmediate();
    editor.edit(0, 'Changed while saving');
    assert.equal(byId('undo').disabled, true);
    pending.resolve(Response.json(proof(notesRevision('v2', 'Cue'))));
    await setImmediate();
    byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
    assert.equal(byId('notes-text').value, 'Cue');
    editor.key(byId('notes-text'), 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(byId('notes-text').value, 'Internal agenda');
    editor.key(byId('notes-text'), 'y', { ctrlKey: true });
    await setImmediate();
    assert.equal(byId('notes-text').value, 'Cue');
    editor.input('notes-text', 'Unsubmitted');
    assert.equal(editor.key(byId('notes-text'), 'z', { ctrlKey: true }), true);
    byId('undo').click();
    await setImmediate();
    assert.equal(byId('notes-text').value, 'Unsubmitted');
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideNotes', 0, { slideId: 256, text: 'Cue' }),
        chained(post('v2', change(0, 'Changed while saving'))), chained(post('v3', change(0, 'First slide'))),
        restore('v4', 'v2'), restore('v5')]);
});

test('Slides keeps notes drafts bound to slide IDs when typing and navigating during a save', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [
        notesRevision('v1'), () => pending.promise, notesRevision('v3', 'Revised agenda'),
        notesRevision('v4', 'Revised agenda', 'Speaker cue'),
    ]);
    const { byId } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'First draft');
    editor.key(byId('notes-text'), 's', { ctrlKey: true });
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Saving…');
    editor.input('notes-text', 'Revised agenda');
    byId('next').click();
    assert.equal(byId('notes-text').value, '');
    editor.input('notes-text', 'Speaker cue');

    pending.resolve(Response.json(notesRevision('v2', 'First draft')));
    await setImmediate();
    assert.deepEqual(editor.requests, [get,
        postEdit('v1', 'slideNotes', 0, { slideId: 256, text: 'First draft' }),
        postEdit('v2', 'slideNotes', 0, { slideId: 256, text: 'Revised agenda' }),
        postEdit('v3', 'slideNotes', 1, { slideId: 257, text: 'Speaker cue' })]);
    assert.equal(byId('notes-text').value, 'Speaker cue');
    byId('previous').click();
    assert.equal(byId('notes-text').value, 'Revised agenda');
    assert.equal(byId('save-status').textContent, 'Saved');
});

test('Slides keeps conflicted notes available to copy without overwriting another revision', async t => {
    const editor = await openEditor(t, [notesRevision('v1'), conflict()]);
    const { byId, document } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'Keep this draft');
    byId('next').click();
    editor.save();
    await setImmediate();

    byId('previous').click();
    assert.equal(byId('notes-text').value, 'Keep this draft');
    assert.equal(byId('notes-text').readOnly, true);
    assert.equal(byId('save-status').textContent, 'Reload required');
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Slide 1 · Speaker notes\nKeep this draft/);
    assert.match(original.value, /Slide 1 · Speaker notes\nInternal agenda/);
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideNotes', 0, { slideId: 256, text: 'Keep this draft' })]);
});

test('Slides retries a rejected notes save without moving the draft to the selected slide', async t => {
    const refused = Response.json({ error: 'Speaker notes could not be saved.' }, { status: 422 });
    const editor = await openEditor(t, [notesRevision('v1'), refused, notesRevision('v2', 'Retry this')]);
    const { byId } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'Retry this');
    editor.save();
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Save failed');
    assert.equal(byId('notes-text').value, 'Retry this');
    byId('next').click();
    byId('retry').click();
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Saved');
    assert.equal(byId('notes-text').value, '');
    const request = postEdit('v1', 'slideNotes', 0, { slideId: 256, text: 'Retry this' });
    assert.deepEqual(editor.requests, [get, request, request]);
});

test('Slides refreshes clean notes when a coauthor saves new notes', async t => {
    const original = Object.assign(notesRevision('v1'), { presenceScope: 'presence-deck' });
    const remote = Object.assign(notesRevision('v2', 'New presenter cue'), { presenceScope: 'presence-deck' });
    const editor = await openEditor(t, [original, remote], { collaboration: true });
    const { byId, document } = editor;
    byId('notes-toggle').click();
    const oldField = byId('notes-text');
    await editor.advance(5000, 'v2');
    const newField = byId('notes-text');
    assert.notEqual(newField, oldField);
    assert.equal(document.activeElement, newField);
    assert.equal(newField.value, 'New presenter cue');
    assert.deepEqual(editor.requests, [get, get]);
});

test('Slides shows read-only notes and a message when notes are unavailable', async t => {
    const data = notesRevision('v1');
    data.canEdit = false;
    delete data.deck.slides[1].notes;
    const { byId, requests } = await openEditor(t, [data], { status: 'Read-only' });
    byId('notes-toggle').click();
    assert.equal(byId('notes-text').value, 'Internal agenda');
    assert.equal(byId('notes-text').readOnly, true);
    byId('next').click();
    assert.equal(byId('notes-text').hidden, true);
    assert.match(byId('notes-status').textContent, /PowerPoint/);
    assert.deepEqual(requests, [get]);
});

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
    assertThumbnailLabel(second, 2);
    for (const img of [first.querySelector('img'), canvas.querySelector('img')]) {
        assert.equal(img.getAttribute('src'), picture);
        assert.equal(img.getAttribute('decoding'), 'async');
    }

    observer.show(second, true);
    assert.equal(thumbnail(1), 'Another slide');
    assertThumbnailLabel(second, 2);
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

test('Slides reveals the current thumbnail within the rail on navigation and resize', async t => {
    let resizeRail;
    const editor = await openEditor(t, [revision('v1')], {
        onObserveResize(target, callback) {
            if (target.id === 'thumbnails') resizeRail = callback;
        },
    });
    const { byId } = editor;
    const rail = byId('thumbnails');
    const stage = byId('canvas').parentElement;
    const [first, second] = rail.children;
    Object.defineProperties(rail, {
        clientWidth: { value: 120 },
        clientHeight: { value: 80 },
    });
    rail.getBoundingClientRect = () => ({ left: 10, top: 20 });
    first.getBoundingClientRect = () => ({ left: 10 - rail.scrollLeft, right: 110 - rail.scrollLeft, top: 20, bottom: 100 });
    second.getBoundingClientRect = () => ({ left: 110 - rail.scrollLeft, right: 210 - rail.scrollLeft, top: 20, bottom: 100 });
    stage.scrollLeft = 52;
    stage.scrollTop = 34;
    byId('next').click();
    assert.equal(rail.scrollLeft, 80);
    assert.deepEqual([stage.scrollLeft, stage.scrollTop], [52, 34]);
    rail.scrollLeft = 0;
    editor.key(byId('next'), 'ArrowRight');
    assert.equal(rail.scrollLeft, 0);
    resizeRail();
    assert.deepEqual([rail.scrollLeft, stage.scrollLeft, stage.scrollTop], [80, 52, 34]);
});

const projectedChart = {
    kind: 'column', title: 'Water use', labels: ['North', 'South'],
    format: '0.0" L"', legend: true,
    series: [{ name: 'Measured', values: [25.5, 0] }, { name: 'Budget', values: [30, null] }],
};

test('Slides uses chart shape geometry in all slide views and opens the saved chart values', async t => {
    const data = revision('v1');
    data.canEdit = false;
    data.deck.slides[0].shapes.push({
        ...shape([]), id: 8, x: 10, y: 20, width: 60, height: 40,
        chart: { ...projectedChart, start: {}, end: {} },
    });
    const { byId, document, key, requests } = await openEditor(t, [data], { status: 'Read-only' });
    const canvas = byId('canvas');
    const box = canvas.querySelector('.shape-chart');
    const graphic = box.querySelector('svg');
    const thumbnail = byId('thumbnails').querySelector('.shape-chart');
    assert.deepEqual([box.style.left, box.style.top, box.style.width, box.style.height], ['10%', '20%', '60%', '40%']);
    assert.equal(graphic.getAttribute('viewBox'), '0 0 150 100');
    assert.match(graphic.getAttribute('aria-label'), /Water use.*Column chart.*Saved chart data/);
    assert.doesNotMatch(graphic.textContent, /Saved chart data/);
    assert.equal(thumbnail.querySelector('svg').outerHTML, graphic.outerHTML);
    assert.equal(thumbnail.querySelector('button'), null);
    assert.equal(box.matches('.selectable'), false);

    const button = box.querySelector('button');
    assert.equal(button.getAttribute('aria-label'), 'Chart data for ' + projectedChart.title);
    assert.ok(box.classList.contains('chart-has-action'));
    button.focus();
    assert.equal(document.activeElement, button);
    assert.equal(key(button, 'Enter'), true);
    button.click();
    const pane = byId('chart-pane');
    assert.equal(pane.hidden, false);
    assert.ok(pane.matches('main > aside'));
    assert.equal(byId('chart-heading').textContent, projectedChart.title);
    assert.equal(byId('chart-data-status').textContent, 'Saved chart data. This chart is read-only.');
    assert.deepEqual([...byId('chart-values').rows].map(row => [...row.cells].map(cell => cell.textContent)), [
        ['Category', 'Measured', 'Budget'],
        ['North', '25.5 L', '30.0 L'],
        ['South', '0.0 L', 'No value'],
    ]);
    assert.equal(byId('chart-values').querySelectorAll('th[scope="row"]').length, 2);
    byId('chart-close').click();
    assert.equal(pane.hidden, true);
    assert.equal(document.activeElement, button);
    byId('present').click();
    assert.equal(canvas.querySelector('.shape-chart svg').outerHTML, graphic.outerHTML);
    assert.equal(canvas.querySelector('.slide-chart-data, .chart-has-action'), null);
    assert.deepEqual(requests, [get]);
});

test('Slides moves a chart, replots at the new size and keeps Chart data separate from dragging', async t => {
    function chartRevision(version, x, width) {
        const data = identifiedRevision(version);
        delete data.presenceScope;
        data.deck.slides[0].shapes.push({
            ...shape([]), id: 8, x, width, chart: projectedChart, chartTransform: { canMove: true, canResize: true },
        });
        return data;
    }
    const { byId, key, requests, document } = await openEditor(t, [
        chartRevision('v1', 10, 70), proof(chartRevision('v2', 11, 70)), proof(chartRevision('v3', 11, 80)),
        proof(chartRevision('v4', 11, 70)),
    ]);
    const canvas = byId('canvas'), chart = canvas.querySelector('.shape-chart');
    const button = chart.querySelector('button');
    const plot = chart.querySelector('svg');
    chart.focus();
    key(chart, 'ArrowRight');
    await setImmediate();
    assert.equal(chart.style.left, '11%');
    assert.equal(chart.querySelector('svg'), plot);
    key(canvas.querySelector('[data-handle="e"]'), 'ArrowRight', { shiftKey: true });
    await setImmediate();
    assert.equal(chart.style.width, '80%');
    assert.equal(chart.querySelector('button'), button);
    assert.equal(chart.querySelector('svg').getAttribute('viewBox'), '0 0 160 100');
    assert.equal(byId('thumbnails').querySelector('.shape-chart svg').getAttribute('viewBox'), '0 0 160 100');
    byId('undo').click();
    await setImmediate();
    assert.equal(canvas.querySelector('.shape-chart').style.width, '70%');
    const trigger = canvas.querySelector('.slide-chart-data');
    trigger.click();
    assert.equal(byId('chart-pane').hidden, false);
    assert.equal(document.activeElement, byId('chart-close'));
    assert.ok(canvas.querySelector('.object-frame'));
    assert.equal(byId('editor-tab-chart').hidden, false);
    assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { shape: 8, x: 11 }),
        chained(postEdit('v2', 'transform', 0, { shape: 8, width: 80 })), restore('v3')]);
});

test('Slides displays only the chart handles allowed by PowerPoint frame locks', async t => {
    const data = revision('v1');
    const permissions = [{ canMove: false, canResize: true }, { canMove: true, canResize: false }, null];
    data.deck.slides[0].shapes = permissions.map((chartTransform, index) =>
        ({ ...shape([]), id: 8 + index, chart: projectedChart, chartTransform }));
    const { byId, key, requests } = await openEditor(t, [data]);
    const canvas = byId('canvas');
    const [fixed, movable, locked] = canvas.querySelectorAll('.shape-chart');
    const handles = () => [...canvas.querySelectorAll('[data-handle]')].map(button => button.dataset.handle).sort();
    fixed.click();
    assert.deepEqual(handles(), ['e', 's', 'se']);
    key(fixed, 'ArrowRight');
    key(fixed, 'Delete');
    movable.click();
    assert.deepEqual(handles(), ['move']);
    assert.equal(locked.matches('.selectable'), false);
    assert.ok(locked.querySelector('.slide-chart-data'));
    assert.deepEqual(requests, [get]);
});

test('Slides uses cached series precision for chart data and keeps the axis format', async t => {
    const data = revision('v1');
    data.deck.slides[0].shapes.push({
        ...shape([]), id: 8, width: 90, height: 75,
        chart: {
            kind: 'line', title: 'On-time delivery', format: '0%', minimum: 0.8, maximum: 1, majorUnit: 0.1,
            labels: ['Apr', 'Jul', 'Sep'],
            series: [
                { name: 'Target', values: [0.96, 0.96, 0.96], dataFormat: '0.0%' },
                { name: 'Actual', values: [0.934, 0.898, 0.95], dataFormat: '0.0%' },
            ],
        },
    });
    const { byId } = await openEditor(t, [data]);
    const canvas = byId('canvas');
    assert.deepEqual([...canvas.querySelectorAll('.shape-chart svg text[text-anchor="end"]:not([font-size])')]
        .map(tick => tick.textContent), ['80%', '90%', '100%']);
    canvas.querySelector('.slide-chart-data').click();
    assert.equal(byId('chart-pane').hidden, false);
    assert.deepEqual([...byId('chart-values').tBodies[0].rows].map(row => [...row.cells].map(cell => cell.textContent)), [
        ['Apr', '96.0%', '93.4%'],
        ['Jul', '96.0%', '89.8%'],
        ['Sep', '96.0%', '95.0%'],
    ]);
});

function chartPointRevision(version, value = 0.95) {
    const data = identifiedRevision(version, [firstSlide, secondSlide, thirdSlide, [259, 'Chart slide']]);
    delete data.presenceScope;
    data.deck.slides[3].shapes.push({
        ...shape([]), id: 8, width: 90, height: 75, chartSeriesIds: [4, 17],
        chart: {
            kind: 'line', title: 'On-time delivery', format: '0%', minimum: 0.8, maximum: 1,
            labels: ['Apr', 'Jul', 'Sep'],
            series: [
                { name: 'Target', values: [0.96, null, 0.96], dataFormat: '0.0%' },
                { name: 'Actual', values: [0.934, 0.898, value], dataFormat: '0.0%' },
            ],
        },
    });
    return data;
}

const chartPointPost = (version, expected, value) => postEdit(version, 'chartPoint', 3, {
    shape: 8, chartPoint: { slideId: 259, series: 17, point: 2, expected, value },
});

function unloadBlocked({ document: { defaultView: window } }) {
    return !window.dispatchEvent(new window.Event('beforeunload', { cancelable: true }));
}

function openPointChart(editor) {
    editor.byId('thumbnails').children[3].click();
    editor.byId('canvas').querySelector('.slide-chart-data').click();
    return editor.byId('chart-values').tBodies[0].rows[2].cells[2];
}

function submitSeriesStyle(editor) {
    const form = editor.byId('chart-pane').querySelector('form');
    form.dispatchEvent(new editor.document.defaultView.SubmitEvent('submit', {
        cancelable: true, submitter: editor.byId('chart-point-apply'),
    }));
}

function styledChart(version, style = {}) {
    const data = chartPointRevision(version);
    const shape = data.deck.slides[3].shapes[1];
    shape.chartSeriesEdits = { colors: [0, 1], lines: [1] };
    Object.assign(shape.chart.series[1], { color: '#AABBCC', markers: true }, style);
    return data;
}

test('Slides Chart tab follows selection and keeps an edited series bound to its original chart', async t => {
    const data = styledChart('v1');
    data.deck.slides[3].shapes[1].chartTransform = { canMove: true };
    const editor = await openEditor(t, [data]);
    const { byId, document, key, requests } = editor;
    const ribbon = document.defaultView.CellBridgeRibbon;
    assert.equal(ribbon.select('Chart'), false);
    byId('thumbnails').children[3].click();
    const chart = byId('canvas').querySelector('.shape-chart');
    chart.focus();
    assert.equal(ribbon.select('Chart'), true);
    byId('chart-format').click();
    assert.equal(byId('chart-pane').hidden, false);
    assert.equal(byId('chart-format-view').hidden, false);
    assert.equal(byId('chart-data-view').hidden, true);
    byId('chart-series-list').lastElementChild.click();
    byId('chart-series-dashed').click();
    assert.equal(byId('chart-show-data').disabled, true);
    assert.equal(unloadBlocked(editor), true);
    ribbon.select('Home');
    assert.ok(byId('new-slide').disabled);
    assert.ok(byId('insert-image').disabled);
    assert.ok(byId('delete-chart').disabled);
    assert.equal(ribbon.commands.get('new-slide').execute(), false);
    assert.equal(byId('chart-point-apply').disabled, false);
    byId('canvas').click();
    assert.equal(ribbon.select('Chart'), false);
    assert.equal(byId('chart-pane').hidden, false);
    submitSeriesStyle(editor);
    await setImmediate();
    assert.match(byId('chart-point-status').textContent, /original chart/);
    byId('previous').click();
    byId('next').click();
    assert.ok(byId('canvas').querySelector('.shape-chart[data-selected]'));
    assert.ok(byId('chart-series-dashed').checked);
    assert.equal(ribbon.select('Chart'), true);
    key(byId('chart-series-dashed'), 'Escape');
    assert.equal(unloadBlocked(editor), false);
    assert.equal(byId('new-slide').disabled, false);
    byId('chart-show-data').click();
    assert.equal(byId('chart-data-view').hidden, false);
    assert.equal(key(byId('chart-show-data'), 'Home'), true);
    assert.equal(byId('position').value, 'Slide 4 of 4');
    key(byId('chart-show-data'), 'Escape');
    assert.equal(byId('chart-pane').hidden, true);
    assert.equal(document.activeElement, byId('chart-format'));
    byId('chart-data').click();
    byId('canvas').click();
    assert.equal(byId('chart-pane').hidden, true);
    assert.equal(ribbon.select('Chart'), false);
    assert.deepEqual(requests, [get]);
});

test('Slides styles the rendered series in Chart data and restores its appearance through Undo and Redo', async t => {
    const changes = { color: '#2058AE', dashed: true, markers: false };
    const editor = await openEditor(t, [styledChart('v1'), proof(styledChart('v2', changes)),
        proof(styledChart('v3')), proof(styledChart('v4', changes))]);
    const { byId, document, requests } = editor;
    const value = openPointChart(editor).querySelector('button');
    byId('chart-show-format').click();
    const styles = () => byId('chart-series-list').querySelectorAll('.chart-series-edit');
    styles()[1].click();
    assert.equal(byId('chart-series-name').textContent, 'Actual');
    assert.equal(document.activeElement, byId('chart-series-color'));
    assert.equal(byId('chart-series-color').value, '#aabbcc');
    assert.equal(byId('chart-series-markers').checked, true);
    assert.equal(value.disabled, true);
    byId('chart-series-color').click();
    byId('editor-color-palette').querySelector('[data-color="#2058ae"]').click();
    byId('chart-series-dashed').click();
    byId('chart-series-markers').click();
    assert.equal(unloadBlocked(editor), true);
    submitSeriesStyle(editor);
    assert.equal(byId('chart-series-markers').disabled, true);
    await setImmediate();
    assert.equal(byId('chart-pane').hidden, false);
    assert.equal(byId('chart-series-editor').hidden, true);
    assert.equal(document.activeElement, styles()[1]);
    assert.equal(unloadBlocked(editor), false);
    const line = () => byId('canvas').querySelector('svg [stroke="#2058AE"][stroke-dasharray="5 4"]');
    assert.ok(line());
    byId('chart-close').click();
    byId('undo').click();
    await setImmediate();
    assert.equal(line(), null);
    byId('redo').click();
    await setImmediate();
    assert.ok(line());
    assert.deepEqual(requests, [get, postEdit('v1', 'chartSeries', 3, {
        shape: 8, chartSeries: { slideId: 259, series: 1, ...changes },
    }), restore('v2'), restore('v3')]);
});

test('Slides exposes only permitted series fields and submits only the changed line property', async t => {
    function data(version, dashed) {
        const data = styledChart(version, { dashed });
        const shape = data.deck.slides[3].shapes[1];
        delete shape.chartSeriesIds;
        shape.chartSeriesEdits.colors = [0];
        return data;
    }
    const editor = await openEditor(t, [data('v1', false), proof(data('v2', true))]);
    const { byId, document } = editor;
    openPointChart(editor);
    byId('chart-show-format').click();
    const [target, actual] = byId('chart-series-list').querySelectorAll('.chart-series-edit');
    assert.doesNotMatch(byId('chart-data-status').textContent, /read-only/);
    target.click();
    assert.ok(byId('chart-series-dashed').parentElement.hidden);
    assert.ok(byId('chart-series-markers').disabled);
    editor.input('chart-series-color', '#aaaabb');
    byId('chart-point-cancel').click();
    assert.equal(document.activeElement, target);
    assert.equal(unloadBlocked(editor), false);
    actual.click();
    assert.ok(byId('chart-series-color').parentElement.hidden);
    assert.equal(document.activeElement, byId('chart-series-dashed'));
    submitSeriesStyle(editor);
    assert.equal(document.activeElement, actual);
    actual.click();
    byId('chart-series-dashed').click();
    submitSeriesStyle(editor);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'chartSeries', 3, {
        shape: 8, chartSeries: { slideId: 259, series: 1, dashed: true },
    })]);
});

test('Slides keeps section and chart style commands out of read-only presentations', async t => {
    const data = styledChart('v1');
    data.canEdit = false;
    Object.assign(data.deck.slides[3], { canRenameSection: true, sectionName: 'Review' });
    const editor = await openEditor(t, [data], { status: 'Read-only' });
    const { byId, document } = editor;
    openPointChart(editor);
    assert.equal(byId('chart-modes').hidden, true);
    assert.equal(byId('chart-series-list').querySelector('.chart-series-edit'), null);
    byId('chart-close').click();
    const label = byId('thumbnails').querySelector('.thumbnail-section');
    label.dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    assert.equal(byId('section-name'), null);
    assert.equal(slideCommands(document).command('rename-section'), undefined);
    assert.deepEqual(editor.requests, [get]);
});

test('Slides recovers updated series controls after a rejected save and allows retry', async t => {
    const editor = await openEditor(t, [styledChart('v1'), Response.json({ error: 'Rejected' }, { status: 400 }),
        proof(styledChart('v2', { markers: false, dashed: true }))]);
    const { byId } = editor;
    openPointChart(editor);
    byId('chart-show-format').click();
    byId('chart-series-list').querySelectorAll('.chart-series-edit')[1].click();
    byId('chart-series-markers').click();
    submitSeriesStyle(editor);
    await setImmediate();
    assert.equal(byId('chart-point-status').textContent, 'Rejected');
    assert.equal(byId('chart-series-markers').checked, false);
    byId('chart-series-dashed').click();
    editor.document.querySelector('.editor-recovery-action button').click();
    const recovery = byId('editor-recovery');
    assert.match(recovery.querySelector('textarea').value, /markers: false[\s\S]*Current chart draft[\s\S]*dashed: true/);
    recovery.close();
    submitSeriesStyle(editor);
    await setImmediate();
    assert.equal(byId('chart-point-status').textContent, 'Style saved.');
    assert.equal(unloadBlocked(editor), false);
});

test('Slides rejects a style saved to the wrong series and recovers the attempted change', async t => {
    const wrong = styledChart('v2');
    wrong.deck.slides[3].shapes[1].chart.series[0].color = '#ABCDEF';
    const editor = await openEditor(t, [styledChart('v1'), wrong]);
    const { byId } = editor;
    openPointChart(editor);
    byId('chart-show-format').click();
    byId('chart-series-list').querySelectorAll('.chart-series-edit')[1].click();
    editor.input('chart-series-color', '#abcdef');
    submitSeriesStyle(editor);
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Reload required');
    assert.ok(byId('chart-series-color').disabled);
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Series 2 · Actual\ncolor: #ABCDEF/);
    assert.match(original.value, /color: #AABBCC/);
});

function chartLabelRevision(version, name = 'Actual', first = 'Apr') {
    const data = chartPointRevision(version);
    const shape = data.deck.slides[3].shapes[1];
    shape.chartSeriesIds = [0, 17];
    shape.chartLabelEdits = { seriesNames: [17], categorySeries: 0, categoryPoints: [0, 2] };
    shape.chart.series[1].name = name;
    shape.chart.labels[0] = first;
    return data;
}

test('Slides saves series and category labels using native series IDs and restores the edited heading', async t => {
    const editor = await openEditor(t, [
        chartLabelRevision('v1'), proof(chartLabelRevision('v2', 'Q3 actual')),
        proof(chartLabelRevision('v3', 'Q3 actual', 'April')), proof(chartLabelRevision('v4', 'Q3 actual')),
        proof(chartLabelRevision('v5', 'Q3 actual', 'April')),
    ]);
    const { byId, document, requests } = editor;
    openPointChart(editor);
    const table = byId('chart-values');
    const series = () => table.tHead.querySelector('.chart-label-edit');
    const category = () => table.tBodies[0].querySelector('.chart-label-edit');
    assert.deepEqual([...table.querySelectorAll('.chart-label-edit')].map(button => button.textContent),
        ['Actual', 'Apr', 'Sep']);
    assert.equal(table.tHead.rows[0].cells[1].querySelector('button'), null);
    series().click();
    const field = table.tHead.querySelector('#chart-point-value');
    assert.equal(document.activeElement, field);
    assert.equal(field.maxLength, 120);
    assert.equal(field.inputMode, 'text');
    assert.equal(field.value, 'Actual');
    assert.equal(byId('chart-point-value').getAttribute('aria-label'), 'Series name');
    editor.input(field.id, 'Q3 actual');
    assert.equal(unloadBlocked(editor), true);
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assert.equal(document.activeElement, series());
    assert.equal(series().textContent, 'Q3 actual');
    assert.equal(unloadBlocked(editor), false);
    category().click();
    assert.equal(byId('chart-point-value').getAttribute('aria-label'), 'Category label');
    editor.input(field.id, 'April');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assert.equal(document.activeElement, category());
    assert.equal(category().textContent, 'April');
    assert.equal(byId('chart-point-status').textContent, 'Label saved.');
    table.tBodies[0].rows[0].cells[1].querySelector('button').click();
    assert.equal(field.inputMode, 'decimal');
    assert.equal(field.maxLength, 64);
    assert.equal(byId('chart-point-value').getAttribute('aria-label'), 'Target, April (percent)');
    byId('chart-point-cancel').click();
    byId('chart-close').click();
    byId('undo').click();
    await setImmediate();
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'chartLabel', 3, { shape: 8,
            chartLabel: { slideId: 259, series: 17, expected: 'Actual', text: 'Q3 actual' } }),
        chained(postEdit('v2', 'chartLabel', 3, { shape: 8,
            chartLabel: { slideId: 259, series: 0, point: 0, expected: 'Apr', text: 'April' } })),
        restore('v3'), restore('v4'),
    ]);
    openPointChart(editor);
    assert.equal(category().textContent, 'April');
});

test('Slides tabs through writable chart labels and values in row order, skipping styles and gaps', async t => {
    function data(version, name, first) {
        const data = chartLabelRevision(version, name, first);
        data.deck.slides[3].shapes[1].chartSeriesEdits = { colors: [0, 1] };
        return data;
    }
    const editor = await openEditor(t, [data('v1'), proof(data('v2', 'Actuals')), proof(data('v3', 'Actuals', 'April'))]);
    const { byId, document, key, input, requests } = editor;
    openPointChart(editor);
    const table = byId('chart-values');
    const field = () => table.querySelector('#chart-point-value');
    const tab = (shiftKey = false) => assert.equal(key(field(), 'Tab', { shiftKey }), false);
    const active = (row, column, value) => {
        assert.equal(document.activeElement, field());
        assert.equal(field().closest('td, th'), table.rows[row].cells[column]);
        assert.equal(field().value, value);
        assert.deepEqual([field().selectionStart, field().selectionEnd], [0, value.length]);
    };
    table.tHead.querySelector('.chart-label-edit').click();
    active(0, 2, 'Actual');
    input(field().id, 'Actuals');
    tab();
    await setImmediate();
    active(1, 0, 'Apr');
    input(field().id, 'April');
    tab(true);
    await setImmediate();
    active(0, 2, 'Actuals');
    tab(true);
    assert.equal(document.activeElement, table.parentElement);
    table.rows[1].cells[2].querySelector('button').click();
    tab();
    active(2, 2, '89.8');
    tab(true);
    active(1, 2, '93.4');
    assert.equal(field().getAttribute('aria-label'), 'Actuals, April (percent)');
    tab();
    tab();
    active(3, 0, 'Sep');
    tab();
    active(3, 1, '96');
    tab();
    active(3, 2, '95');
    tab();
    assert.equal(document.activeElement, byId('chart-close'));
    assert.deepEqual(requests, [get,
        postEdit('v1', 'chartLabel', 3, { shape: 8,
            chartLabel: { slideId: 259, series: 17, expected: 'Actual', text: 'Actuals' } }),
        chained(postEdit('v2', 'chartLabel', 3, { shape: 8,
            chartLabel: { slideId: 259, series: 0, point: 0, expected: 'Apr', text: 'April' } })),
    ]);
});

test('Slides commits a chart blur once and opens the clicked cell only after the save succeeds', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [chartPointRevision('v1'), () => pending.promise]);
    const { byId, document, input, key, requests } = editor;
    const cell = openPointChart(editor);
    const table = byId('chart-values');
    cell.querySelector('button').click();
    const field = cell.querySelector('#chart-point-value');
    assert.equal(document.activeElement, field);
    assert.equal(byId('chart-point-apply').hidden, false);
    input(field.id, '95.6%');
    const other = table.rows[1].cells[1].querySelector('button');
    other.focus();
    other.click();
    await setImmediate();
    assert.equal(field.readOnly, true);
    assert.equal(field.value, '95.6%');
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.956)]);
    pending.resolve(Response.json(proof(chartPointRevision('v2', 0.956))));
    await setImmediate();
    assert.equal(table.rows[3].cells[2].textContent, '95.6%');
    assert.equal(document.activeElement, table.rows[1].cells[1].querySelector('input'));
    assert.equal(document.activeElement.value, '96');
    input(field.id, 'invalid');
    key(field, 'Tab');
    table.rows[3].cells[2].querySelector('button').click();
    assert.equal(field.closest('td'), table.rows[1].cells[1]);
    assert.equal(field.getAttribute('aria-invalid'), 'true');
    assert.equal(field.value, 'invalid');
    assert.equal(unloadBlocked(editor), true);
    key(field, 'Escape');
    assert.equal(table.querySelector('input'), null);
    assert.equal(document.activeElement, table.rows[1].cells[1].querySelector('button'));
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.956)]);
});

test('Slides saves a chart value on blur without taking focus back or saving a canceled edit', async t => {
    const editor = await openEditor(t, [chartPointRevision('v1'), proof(chartPointRevision('v2', 0.956))]);
    const { byId, document, input, requests } = editor;
    openPointChart(editor).querySelector('button').click();
    const table = byId('chart-values');
    input('chart-point-value', '95.6');
    table.parentElement.focus();
    await setImmediate();
    assert.equal(document.activeElement, table.parentElement);
    assert.equal(table.rows[3].cells[2].textContent, '95.6%');
    table.rows[3].cells[2].querySelector('button').click();
    input('chart-point-value', '99');
    byId('chart-point-cancel').focus();
    byId('chart-point-cancel').click();
    assert.equal(table.querySelector('input'), null);
    assert.equal(table.rows[3].cells[2].textContent, '95.6%');
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.956)]);
});

test('Slides waits for composition before committing a localized chart number on blur', async t => {
    function data(version, value) {
        const data = chartPointRevision(version, value);
        data.deck.slides[3].shapes[1].chart.series[1].dataFormat = '0.00" L"';
        return data;
    }
    const editor = await openEditor(t, [data('v1', 0.95), proof(data('v2', 0.96))]);
    const { byId, document, input, key, requests } = editor;
    openPointChart(editor).querySelector('button').click();
    const field = byId('chart-point-value');
    assert.equal(field.value, (0.95).toLocaleString());
    field.dispatchEvent(new document.defaultView.CompositionEvent('compositionstart'));
    input(field.id, (0.96).toLocaleString());
    key(field, 'Enter', { isComposing: true });
    field.blur();
    await setImmediate();
    assert.deepEqual(requests, [get]);
    field.dispatchEvent(new document.defaultView.CompositionEvent('compositionend'));
    await setImmediate();
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.96)]);
    assert.equal(byId('chart-values').rows[3].cells[2].textContent, (0.96).toLocaleString() + ' L');
});

test('Slides switches from an unchanged chart value to another cell or series controls in one click', async t => {
    const editor = await openEditor(t, [styledChart('v1')]);
    const { byId, document, requests } = editor;
    openPointChart(editor).querySelector('button').click();
    const table = byId('chart-values');
    const next = table.rows[1].cells[2];
    next.querySelector('button').click();
    assert.equal(document.activeElement, next.querySelector('input'));
    assert.equal(document.activeElement.value, '93.4');
    byId('chart-show-format').click();
    byId('chart-series-list').querySelector('.chart-series-edit').click();
    assert.equal(document.activeElement, byId('chart-series-color'));
    assert.equal(table.querySelector('input'), null);
    assert.deepEqual(requests, [get]);
});

test('Slides validates label drafts and keeps the text for recovery if a different category changed', async t => {
    const wrong = chartLabelRevision('v2');
    wrong.deck.slides[3].shapes[1].chart.labels[1] = 'April';
    const editor = await openEditor(t, [chartLabelRevision('v1'), wrong]);
    const { byId, requests } = editor;
    openPointChart(editor);
    const button = byId('chart-values').querySelector('tbody .chart-label-edit');
    button.click();
    for (const invalid of [' ', 'x'.repeat(121), 'a\u2028b']) {
        editor.input('chart-point-value', invalid);
        editor.key(editor.byId('chart-point-value'), 'Enter');
        assert.match(byId('chart-point-status').textContent, /120 characters/);
    }
    byId('chart-point-cancel').click();
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(requests, [get]);
    button.click();
    editor.input('chart-point-value', 'April');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assert.equal(byId('chart-point-value').readOnly, true);
    assert.equal(byId('save-status').textContent, 'Reload required');
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Category Apr .*\nProposed label: April/);
    assert.match(original.value, /Original label: Apr/);
});

test('Slides keeps chart labels read-only without a matching permission and native series', async t => {
    for (const permissions of [null, { seriesNames: [1], categorySeries: 1, categoryPoints: [0] },
        { categoryPoints: [0], seriesNames: [] }]) {
        const data = chartLabelRevision('v1');
        data.deck.slides[3].shapes[1].chartLabelEdits = permissions;
        const editor = await openEditor(t, [data]);
        assert.ok(openPointChart(editor).querySelector('.chart-point-edit'));
        assert.equal(editor.byId('chart-values').querySelector('th button'), null);
    }
});

test('Slides saves one percent chart point by native address and reverses the saved point', async t => {
    const editor = await openEditor(t, [
        chartPointRevision('v1'), proof(chartPointRevision('v2', 0.956)), proof(chartPointRevision('v3')),
        proof(chartPointRevision('v4', 0.956)),
    ]);
    const { byId, document, requests } = editor;
    const cell = openPointChart(editor);
    const button = cell.querySelector('button');
    assert.equal(button.getAttribute('aria-label'), 'Edit Actual, Sep, 95.0%');
    button.click();
    assert.equal(document.activeElement, byId('chart-point-value'));
    assert.equal(byId('chart-point-value').getAttribute('aria-label'), 'Actual, Sep (percent)');
    assert.equal(byId('chart-point-value').value, '95');
    editor.input('chart-point-value', '95.6');
    assert.deepEqual(requests, [get]);
    assert.equal(cell.textContent, '95.0%');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.956)]);
    assert.equal(byId('chart-pane').hidden, false);
    assert.equal(byId('chart-point-value'), null);
    assert.equal(byId('chart-point-status').textContent, 'Value saved.');
    assert.equal(document.activeElement.textContent, '95.6%');
    byId('chart-close').click();
    byId('undo').click();
    await setImmediate();
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(requests, [
        get, chartPointPost('v1', 0.95, 0.956), restore('v2'), restore('v3'),
    ]);
    assert.equal(openPointChart(editor).textContent, '95.6%');
});

test('Slides preserves extra percent digits and rejects invalid input, no-ops and canceled drafts', async t => {
    const editor = await openEditor(t, [chartPointRevision('v1', 0.950000000000123)]);
    const { byId, document, requests } = editor;
    const button = openPointChart(editor).querySelector('button');
    assert.equal(button.textContent, '95.0000000000123%');
    button.click();
    assert.equal(byId('chart-point-value').value, '95.0000000000123');
    for (const invalid of ['', 'NaN', '1e500', '1e-500', '95.00000000001234', '95.6.1']) {
        editor.input('chart-point-value', invalid);
        editor.key(editor.byId('chart-point-value'), 'Enter');
        assert.match(byId('chart-point-status').textContent, /15 significant digits/);
        assert.equal(byId('chart-point-value').getAttribute('aria-invalid'), 'true');
    }
    editor.input('chart-point-value', '95.0000000000123%');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    assert.equal(byId('chart-point-status').textContent, 'Value unchanged.');
    assert.equal(document.activeElement, button);
    button.click();
    editor.input('chart-point-value', '98');
    assert.equal(byId('save-status').textContent, 'Draft');
    byId('chart-point-cancel').click();
    assert.equal(byId('save-status').textContent, 'Saved');
    assert.equal(document.activeElement, button);
    button.click();
    editor.input('chart-point-value', '99');
    assert.equal(editor.key(byId('chart-point-value'), 'Escape'), false);
    assert.equal(byId('chart-point-value'), null);
    assert.equal(byId('chart-pane').hidden, false);
    assert.equal(document.activeElement, button);
    assert.deepEqual(requests, [get]);
});

test('Slides keeps chart data readable without valid edit metadata or edit permissions', async t => {
    for (const ids of [undefined, [17], [17, 17], [4, -1], [4, 17.1], [4, '17'], { 0: 4, 1: 17 }]) {
        await t.test(JSON.stringify(ids) ?? 'missing series IDs', async t => {
            const data = chartPointRevision('v1');
            data.deck.slides[3].shapes[1].chartSeriesIds = ids;
            const editor = await openEditor(t, [data]);
            assert.equal(openPointChart(editor).textContent, '95.0%');
            assert.equal(editor.byId('chart-values').querySelector('button'), null);
            assert.equal(editor.byId('chart-values').tBodies[0].rows[1].cells[1].textContent, 'No value');
            assert.deepEqual(editor.requests, [get]);
        });
    }
    const data = chartPointRevision('v1');
    data.canEdit = false;
    const editor = await openEditor(t, [data], { status: 'Read-only' });
    assert.equal(openPointChart(editor).textContent, '95.0%');
    assert.equal(editor.byId('chart-values').querySelector('button'), null);
});

test('Slides keeps a failed chart draft open and allows an explicit retry', async t => {
    const editor = await openEditor(t, [
        chartPointRevision('v1'), () => Response.json({ error: 'The value could not be saved.' }, { status: 400 }),
        chartPointRevision('v2', 0.956),
    ]);
    const cell = openPointChart(editor);
    cell.querySelector('button').click();
    editor.input('chart-point-value', '95.6');
    editor.key(editor.byId('chart-point-value'), 'Tab', { shiftKey: true });
    await setImmediate();
    assert.equal(editor.byId('chart-pane').hidden, false);
    assert.equal(editor.byId('chart-point-value').value, '95.6');
    assert.equal(editor.byId('chart-point-status').textContent, 'The value could not be saved.');
    assert.equal(editor.byId('chart-point-value').readOnly, false);
    editor.byId('chart-values').querySelector('.chart-point-edit').click();
    await setImmediate();
    assert.equal(editor.document.activeElement, cell.querySelector('input'));
    assert.deepEqual(editor.requests, [get, chartPointPost('v1', 0.95, 0.956)]);
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assert.equal(editor.byId('chart-point-status').textContent, 'Value saved.');
    assert.deepEqual(editor.requests, [get, chartPointPost('v1', 0.95, 0.956), chartPointPost('v1', 0.95, 0.956)]);
});

test('Slides drafts warn for unsent chart edits and export newer text after a retryable failure', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [chartPointRevision('v1'), () => pending.promise]);
    const { byId } = editor;
    openPointChart(editor).querySelector('button').click();
    assert.equal(unloadBlocked(editor), false);
    editor.input('chart-point-value', '95.5');
    assert.equal(unloadBlocked(editor), true);
    editor.input('chart-point-value', '95%');
    assert.equal(unloadBlocked(editor), false);
    editor.input('chart-point-value', '95.6');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    assert.equal(byId('chart-point-value').readOnly, true);
    pending.resolve(Response.json({ error: 'The value could not be saved.' }, { status: 400 }));
    await setImmediate();
    assert.equal(byId('chart-point-value').readOnly, false);
    editor.input('chart-point-value', '96');
    editor.document.querySelector('.editor-recovery-action button').focus();
    editor.document.querySelector('.editor-recovery-action button').click();
    const recovery = byId('editor-recovery');
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /Proposed raw value: 0.956[\s\S]*Current chart draft[\s\S]*Proposed raw value: 0.96/);
    assert.match(original.value, /Original raw value: 0.95/);
    recovery.close();
    byId('chart-point-cancel').click();
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(editor.requests, [get, chartPointPost('v1', 0.95, 0.956)]);
});

test('Slides stops chart replay on conflicts and rejects a saved result for another point', async t => {
    const wrong = chartPointRevision('v2');
    wrong.deck.slides[3].shapes[1].chart.series[1].values[1] = 0.956;
    for (const [label, response] of [
        ['version conflict', conflict],
        ['mismatched result', wrong],
        ['uncertain server result', () => Response.json({ error: 'The result is unknown.' }, { status: 500 })],
    ]) {
        await t.test(label, async t => {
            const editor = await openEditor(t, [chartPointRevision('v1'), response]);
            openPointChart(editor).querySelector('button').click();
            editor.input('chart-point-value', '95.6');
            editor.key(editor.byId('chart-point-value'), 'Enter');
            await setImmediate();
            assert.equal(editor.byId('chart-pane').hidden, false);
            assert.equal(editor.byId('chart-point-value').readOnly, true);
            assert.equal(editor.byId('undo').disabled, true);
            assert.equal(editor.byId('save-status').textContent, 'Reload required');
            editor.document.querySelector('.editor-recovery-action button').click();
            const [local, original] = editor.byId('editor-recovery').querySelectorAll('textarea');
            assert.match(local.value, /Slide 4[\s\S]*On-time delivery\nSeries Actual \(ID 17\)\nCategory Sep \(point 3\)\nProposed raw value: 0.956/);
            assert.match(original.value, /Original raw value: 0.95$/);
            editor.key(editor.byId('chart-point-value'), 'Enter');
            await setImmediate();
            assert.deepEqual(editor.requests, [get, chartPointPost('v1', 0.95, 0.956)]);
            editor.byId('editor-recovery').close();
            editor.byId('chart-point-cancel').click();
            editor.byId('chart-close').click();
            editor.document.querySelector('.editor-recovery-action button').click();
            assert.match(local.value, /Proposed raw value: 0.956/);
            assert.match(original.value, /Original raw value: 0.95$/);
        });
    }
});

test('Slides keeps malformed charts out of rendering and object authoring', async t => {
    const data = revision('v1');
    data.deck.width = 80;
    data.deck.slides[0].shapes.push(
        { ...shape([]), id: 8, chart: { ...projectedChart, labels: [null] } },
        { ...shape([]), id: 9, chart: { ...projectedChart, minimum: -Number.MAX_VALUE } },
        { ...shape([]), id: 10, height: 0, chart: projectedChart },
        { ...shape([]), id: 11, x: Number.MAX_VALUE, chart: projectedChart },
        { ...shape([]), id: 12, chart: projectedChart },
    );
    const { byId, requests } = await openEditor(t, [data]);
    const canvas = byId('canvas');
    assert.equal(canvas.querySelectorAll('.shape-chart svg').length, 1);
    assert.equal(canvas.querySelectorAll('.slide-chart-data').length, 1);
    assert.equal(canvas.querySelectorAll('.shape-chart.selectable').length, 0);
    assert.doesNotMatch(canvas.innerHTML, /NaN|Infinity/);
    assert.deepEqual(requests, [get]);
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
    const source = 'data:image/png;base64,AQ==';
    const replacement = 'data:image/png;base64,Ag==';
    const withPicture = (version, images, image) => {
        const data = identifiedRevision(version, [firstSlide, secondSlide]);
        delete data.presenceScope;
        data.deck.images = images;
        data.deck.slides[1].shapes.push({ ...shape([]), id: 2, drawing: { image } });
        return data;
    };
    const editor = await openEditor(t, [withPicture('v1', [source], 0), withAppendedSlide(withPicture('v2', [source], 0)),
        proof(withPicture('v3', [replacement, source], 1)), withAppendedSlide(withPicture('v4', [replacement], 0))],
    { observeThumbnails: true });
    const { byId, document, thumbnail, thumbnailObserver: observer } = editor;
    const rail = byId('thumbnails');
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
    assert.equal(rail.children.length, 3, byId('message').textContent);
    const [first, second] = rail.children;
    observer.show(first, false);
    observer.show(second, true);
    const picture = second.querySelector('img');
    const removed = rail.lastElementChild;
    assert.equal(observer.targets.has(removed), true);
    byId('undo').click();
    await setImmediate();
    assert.equal(observer.targets.has(removed), false, byId('message').textContent);
    assert.equal(removed.isConnected, false);
    observer.show(removed, true);
    assert.deepEqual([...rail.children], [first, second]);
    assert.deepEqual(observer.targets, new Set([first, second]));
    assert.equal(second.querySelector('img'), picture);
    observer.show(second, false);
    observer.show(second, true);
    const remapped = second.querySelector('img');
    assert.equal(remapped.src, source);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual([...observer.targets], [...rail.children]);
    assert.equal(rail.children[1], second);
    assert.notEqual(second.querySelector('img'), remapped);
    assert.equal(second.querySelector('img').src, replacement);
    assert.equal(rail.lastElementChild.querySelectorAll('.shape').length, 2);

    const window = document.defaultView;
    window.dispatchEvent(new window.Event('pagehide'));
    assert.equal(observer.targets.size, 0);
    observer.show(first, true);
    assert.equal(thumbnail(0), '');
    window.dispatchEvent(new window.Event('pageshow'));
    assert.deepEqual([...observer.targets], [...rail.children]);
    observer.show(first, true);
    assert.equal(thumbnail(0), firstSlide[1]);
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
    const format = { bold: true, italic: true, underline: true, strike: true, fontFamily: 'Arial',
        list: 'number', fontSize: 37.25, color: '#BC1234', align: 'right' };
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
    assert.equal(editor.key(detail, 'u', { ctrlKey: true }), false);
    editor.byId('strike').click();
    editor.controlValue('font-family', 'Arial');
    editor.byId('bullets').click();
    assert.equal(detail.parentElement.dataset.list, 'bullet');
    editor.byId('numbering').click();
    assert.equal(editor.byId('bullets').getAttribute('aria-pressed'), 'false');
    assert.equal(editor.byId('numbering').getAttribute('aria-pressed'), 'true');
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
    for (const { style, dataset } of [detail.parentElement, thumb, presented]) {
        assert.equal(dataset.list, 'number');
        assert.match(style.fontFamily, /Arial/);
        assert.equal(style.textDecoration, 'underline line-through');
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
    const regular = revision('v4');
    for (const data of [original, saved, resized, regular]) {
        const [shape] = data.deck.slides[0].shapes;
        shape.fontSize = 24;
        shape.paragraphs[1].format = {
            fontSize: data === resized || data === regular ? 36 : 450,
            italic: data === saved || data === resized,
        };
    }
    const editor = await openEditor(t, [original, saved, resized, regular]);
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
    assert.equal(editor.byId('undo').disabled, true);
    editor.byId('undo').click();
    assert.equal(field.parentElement.style.fontSize, '36cqw');
    assert.equal(field.parentElement.style.fontStyle, 'italic');
    editor.byId('italic').click();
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
    const first = proof(revision('v3'));
    const second = proof(revision('v4'));
    for (const data of [first, second]) {
        const title = placeholderShape(-1, 4);
        title.paragraphs[0].format = { italic: true, bold: data === first };
        const body = placeholderShape(-2, 2);
        body.paragraphs[0].format = { align: 'center' };
        data.deck.slides.push({ slideId: 259, shapes: [body, title] });
    }
    const editor = await openEditor(t, [revision('v1'), withAppendedSlide(revision('v2')), first, second]);
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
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

    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 1), chained(post('v2',
        { slide: 2, shape: -1, paragraph: 0, text: '', format: { italic: true } },
        { slide: 2, shape: -2, paragraph: 0, text: '', format: { align: 'center' } })),
    chained(post('v3', { slide: 2, shape: 4, paragraph: 0, text: '', format: { bold: false } }))]);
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

function sectionRevision(version, name = 'Review') {
    const data = identifiedRevision(version);
    delete data.presenceScope;
    data.deck.slides.forEach((slide, i) => Object.assign(slide, {
        sectionName: i ? name : 'Review', canRenameSection: true,
    }));
    return data;
}

test('Slides renames a section in place by member slide ID and restores the correct labels and focus', async t => {
    const editor = await openEditor(t, [sectionRevision('v1'), proof(sectionRevision('v2', 'Results')),
        proof(sectionRevision('v3')), proof(sectionRevision('v4', 'Results'))]);
    const { byId, document, key, requests } = editor;
    const rail = byId('thumbnails');
    const labels = () => [...rail.querySelectorAll('.thumbnail-section')].map(label => label.textContent);
    rail.lastElementChild.querySelector('.thumbnail-section').dispatchEvent(
        new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    const field = byId('section-name');
    assert.equal(document.activeElement, field);
    assert.equal(field.value, 'Review');
    assert.deepEqual([field.selectionStart, field.selectionEnd], [0, 6]);
    editor.input('section-name', 'Results');
    assert.equal(unloadBlocked(editor), true);
    key(field, 'Enter');
    await setImmediate();
    assert.equal(byId('section-name'), null);
    assert.equal(unloadBlocked(editor), false);
    assert.equal(document.activeElement, rail.lastElementChild);
    assert.deepEqual(labels(), ['Review', 'Results', 'Results']);
    const buttons = [...rail.children];
    const text = editor.fields()[0];
    text.focus();
    text.setSelectionRange(1, 4, 'backward');
    const stage = byId('canvas').parentElement;
    stage.scrollTop = 90;
    rail.scrollTop = 45;
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(labels(), ['Review', 'Review', 'Review']);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(labels(), ['Review', 'Results', 'Results']);
    buttons.forEach((button, index) => assert.equal(rail.children[index], button));
    assert.equal(editor.fields()[0], text);
    assert.equal(document.activeElement, text);
    assert.deepEqual([text.selectionStart, text.selectionEnd, text.selectionDirection], [1, 4, 'backward']);
    assert.deepEqual([stage.scrollTop, rail.scrollTop], [90, 45]);
    assert.deepEqual(requests, [get, postEdit('v1', 'renameSection', 2, { slideId: 258, text: 'Results' }),
        restore('v2'), restore('v3')]);
});

test('Slides supports section rename from keyboard, menu and palette with Escape and blur', async t => {
    const editor = await openEditor(t, [sectionRevision('v1', null), proof(sectionRevision('v2', 'Forecast'))]);
    const { byId, document, key, requests } = editor;
    const button = byId('thumbnails').children[1];
    button.focus();
    assert.match(button.getAttribute('aria-keyshortcuts'), /F2/);
    key(button, 'F2');
    assert.equal(byId('section-name').value, '');
    editor.input('section-name', 'Discard');
    key(document.activeElement, 'Escape');
    assert.equal(document.activeElement, button);
    assert.equal(unloadBlocked(editor), false);
    key(button, 'F10', { shiftKey: true });
    slideMenuItems(document).get('Rename section').click();
    assert.equal(document.activeElement, byId('section-name'));
    key(document.activeElement, 'Enter');
    assert.deepEqual(requests, [get]);
    document.defaultView.eval(await readAsset('editor-commands.js'));
    document.querySelector('.editor-command-trigger').click();
    const search = document.querySelector('.editor-command-input');
    search.value = 'Rename section';
    search.dispatchEvent(new document.defaultView.Event('input', { bubbles: true }));
    key(search, 'Enter');
    assert.equal(document.activeElement, byId('section-name'));
    editor.input('section-name', 'Forecast');
    byId('section-name').blur();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'renameSection', 1, { slideId: 257, text: 'Forecast' })]);
    assertThumbnailLabel(byId('thumbnails').children[1], 2, 'Forecast');
});

test('Slides keeps a pending section draft recoverable if a text save removes rename permission', async t => {
    const pending = Promise.withResolvers();
    const saved = sectionRevision('v2');
    saved.deck.slides[0].shapes[0].paragraphs[0].text = 'Changed title';
    delete saved.deck.slides[0].canRenameSection;
    const editor = await openEditor(t, [sectionRevision('v1'), () => pending.promise]);
    const { byId, document, key } = editor;
    editor.edit(0, 'Changed title');
    editor.save();
    await setImmediate();
    key(byId('thumbnails').firstElementChild, 'F2');
    editor.input('section-name', 'Proposed name');
    pending.resolve(Response.json(saved));
    await setImmediate();
    key(byId('section-name'), 'Enter');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Changed title'))]);
    assert.equal(slideCommands(document).command('rename-section'), undefined);
    document.querySelector('.editor-recovery-action button').click();
    assert.match(byId('editor-recovery').querySelector('textarea').value, /Proposed name/);
});

test('Slides blocks section rename without permission and recovers a mismatched rename', async t => {
    const data = sectionRevision('v1');
    delete data.deck.slides[0].canRenameSection;
    const editor = await openEditor(t, [data, sectionRevision('v2')]);
    const { byId, document, key } = editor;
    const [first, second] = byId('thumbnails').children;
    assert.equal(slideCommands(document).command('rename-section'), undefined);
    key(first, 'F2');
    assert.equal(byId('section-name'), null);
    rightClick(first);
    assert.equal(slideMenuItems(document).has('Rename section'), false);
    key(document.activeElement, 'Escape');
    key(second, 'F2');
    editor.input('section-name', 'Budget');
    key(document.activeElement, 'Enter');
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Reload required');
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Rename section\nBudget/);
    assert.match(original.value, /Section name\nReview/);
});

test('Slides labels every sectioned thumbnail and updates membership after a move', async t => {
    const original = identifiedRevision('v1');
    original.deck.slides[0].sectionName = '<Opening>';
    original.deck.slides[1].sectionName = 'Review';
    const moved = identifiedRevision('v2', [secondSlide, firstSlide, thirdSlide]);
    moved.deck.slides[0].sectionName = moved.deck.slides[1].sectionName = 'Review';
    const editor = await openEditor(t, [original, proof(moved), proof({ ...original, version: 'v3' })],
        { collaboration: true, observeThumbnails: true });
    const rail = editor.byId('thumbnails');
    const [first, second, third] = rail.children;
    editor.thumbnailObserver.show(second, true);
    const firstPreview = first.querySelector('.shape');
    const secondPreview = second.querySelector('.shape');
    const [field] = editor.fields();
    assertThumbnailLabel(first, 1, '<Opening>');
    assertThumbnailLabel(second, 2, 'Review');
    assertThumbnailLabel(third, 3);

    const { Event } = editor.document.defaultView;
    const dragStart = new Event('dragstart', { bubbles: true, cancelable: true });
    const dragData = [];
    Object.defineProperty(dragStart, 'dataTransfer', { value: {
        setData(type, value) { dragData.push([type, value]); },
    } });
    first.dispatchEvent(dragStart);
    assert.deepEqual(dragData, [['text/plain', 'Slide 1']]);
    first.dispatchEvent(new Event('dragend', { bubbles: true }));

    editor.menuAction('slide-actions', 'Move slide later');
    await setImmediate();

    const [previous, selected, next] = rail.children;
    assert.deepEqual([...rail.children], [second, first, third]);
    assert.deepEqual(editor.thumbnailObserver.targets, new Set([first, second, third]));
    assert.equal(first.querySelector('.shape'), firstPreview);
    assert.equal(second.querySelector('.shape'), secondPreview);
    assert.equal(third.querySelector('.shape'), null);
    assert.equal(editor.fields()[0], field);
    assert.equal(selected.getAttribute('aria-current'), 'true');
    assertThumbnailLabel(previous, 1, 'Review');
    assertThumbnailLabel(selected, 2, 'Review');
    assertThumbnailLabel(next, 3);
    assert.equal(editor.thumbnail(1), 'First slide');
    selected.focus();
    editor.key(selected, 'ArrowRight');
    assert.equal(editor.document.activeElement, next);
    assert.equal(next.getAttribute('aria-current'), 'true');
    assert.equal(previous.getAttribute('aria-current'), null);
    previous.click();
    assert.deepEqual(editor.values(), [secondSlide[1]]);
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideMove', 0, { target: 1 })]);
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v2'));
    assertThumbnailLabel(rail.children[0], 1, '<Opening>');
});

for (const [changeName, changeRevision, assertInstalled] of [
    ['text', data => { data.deck.slides[1].shapes[0].paragraphs[0].text = 'Updated by the server'; },
        editor => assert.deepEqual(editor.values(), ['Updated by the server'])],
    ['table', data => { data.deck.slides[1].shapes[1].table.rows[0].cells[0].text = 'Updated cell'; },
        editor => assert.equal(editor.byId('canvas').querySelector('td').textContent, 'Updated cell')],
    ['image', data => { data.deck.images[0] = 'data:image/png;base64,Ag=='; },
        editor => assert.match(editor.byId('canvas').querySelector('img').src, /Ag==$/)],
    ['permissions', data => { data.canEdit = false; },
        editor => assert.equal(editor.fields().length, 0)],
    ['order', data => { data.deck.slides.reverse(); },
        editor => assert.deepEqual(editor.values(), [firstSlide[1]])],
]) {
    test(`Slides installs a full revision when a move response has an unexpected ${changeName} change`, async t => {
        const initial = identifiedRevision('v1');
        initial.deck.images = ['data:image/png;base64,AQ=='];
        initial.deck.slides[0].shapes.push({
            ...shape([]), id: 2, table: { canEdit: true, columns: [10], rows: [
                { height: 10, cells: [{ column: 0, colSpan: 1, rowSpan: 1, text: 'Original cell' }] },
            ] },
        }, { ...shape([]), id: 3, drawing: { image: 0 } });
        const moved = structuredClone(initial);
        moved.version = 'v2';
        moved.csrfToken = 'token-v2';
        const [first, second, third] = moved.deck.slides;
        moved.deck.slides = [second, first, third];
        changeRevision(moved);
        const editor = await openEditor(t, [initial, moved], { collaboration: true, observeThumbnails: true });
        const rail = editor.byId('thumbnails');
        const oldButtons = [...rail.children];

        assert.equal(editor.menuAction('slide-actions', 'Move slide later'), true);
        await setImmediate();

        assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideMove', 0, { target: 1 })]);
        assert.ok(oldButtons.every(button => !button.isConnected));
        assert.deepEqual(editor.thumbnailObserver.targets, new Set(rail.children));
        assertInstalled(editor);
    });
}

test('Slides updates thumbnail names when a saved or refreshed revision clears sections', async t => {
    const original = identifiedRevision('v1');
    original.deck.slides[0].sectionName = 'Opening';
    original.deck.slides[1].sectionName = 'Review';
    const localFirst = [256, 'Updated title'];
    const saved = identifiedRevision('v2', [localFirst, secondSlide, thirdSlide]);
    saved.deck.slides[1].sectionName = 'Updated review';
    const remote = identifiedRevision('v3', [secondSlide, localFirst, thirdSlide]);
    const editor = await openEditor(t, [original, saved, remote], { collaboration: true });
    const rail = editor.byId('thumbnails');
    const [first, second] = rail.children;

    editor.edit(0, localFirst[1]);
    editor.save();
    await setImmediate();

    assert.equal(rail.firstElementChild, first);
    assertThumbnailLabel(first, 1);
    assertThumbnailLabel(second, 2, 'Updated review');

    await editor.advance(5000, 'v3');

    assert.deepEqual(editor.requests, [get, post('v1', change(0, localFirst[1])), get]);
    assert.equal(rail.children.length, 3);
    [...rail.children].forEach((button, index) => assertThumbnailLabel(button, index + 1));
    assert.equal(rail.children[1].getAttribute('aria-current'), 'true');
});

test('Slides keeps navigation and paragraph editing available with read-only slide management', async t => {
    const data = identifiedRevision('v1');
    data.deck.slideManagementReadOnly = true;
    const saved = identifiedRevision('v2', [[256, 'Updated title'], secondSlide, thirdSlide]);
    saved.deck.slideManagementReadOnly = true;
    const editor = await openEditor(t, [data, saved], { collaboration: true });
    const rail = editor.byId('thumbnails');
    assert.equal(editor.byId('new-slide').disabled, true);
    editor.byId('slide-actions').click();
    const actions = slideMenuItems(editor.document);
    for (const label of ['Add slide at end', 'Move slide earlier', 'Move slide later', 'Delete slide'])
        assert.ok(isMenuItemDisabled(actions.get(label)), label);
    assert.equal(isMenuItemDisabled(actions.get('Slide background…')), false);
    editor.key(editor.document.activeElement, 'Escape');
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
    const appended = [259, 'Added slide title'];
    const saved = identifiedRevision('v3', [firstSlide, secondSlide, appended]);
    const remote = identifiedRevision('v4', [appended, firstSlide, secondSlide]);
    const title = placeholderShape(-1, 2, appended[1]);
    saved.deck.slides[2].shapes = [title, placeholderShape(-2)];
    remote.deck.slides[0].shapes = [title, placeholderShape(-2, 3, 'Peer body')];
    const editor = await openEditor(t, [identifiedRevision('v1', [firstSlide, secondSlide]),
        withAppendedSlide(identifiedRevision('v2', [firstSlide, secondSlide])), proof(saved), remote], { collaboration: true });
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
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

    await editor.advance(5000, 'v4');

    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 1),
        chained(post('v2', { slide: 2, shape: -1, paragraph: 0, text: appended[1] })), get]);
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

test('Slides does not rebase a conflicted append or change the selection', async t => {
    const editor = await openEditor(t, [identifiedRevision('v1'), conflict], { collaboration: true });
    editor.byId('next').click();
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 2)]);
    assert.equal(editor.byId('position').value, 'Slide 2 of 3');
    assert.equal(editor.values()[0], secondSlide[1]);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides keeps placeholder text when its first save conflicts after insertion', async t => {
    const editor = await openEditor(t, [revision('v1'), withAppendedSlide(revision('v2')),
        conflict, withAppendedSlide(revision('v3'))]);
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
    editor.edit(0, 'Added slide title');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 1),
        chained(post('v2', { slide: 2, shape: -1, paragraph: 0, text: 'Added slide title' })), get]);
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
    editor.menuAction('object-actions', 'Bring forward');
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
    editor.menuAction('object-actions', 'Send to back');
    await setImmediate();
    const posted = change(0, 'Local title');
    assert.deepEqual(editor.requests, [get, post('v1', posted), get, post('v2', posted)]);
    assert.deepEqual(editor.values(), ['Local title', 'Peer detail', 'Footer']);
    assert.match(editor.byId('message').textContent, /Review the current slide/);

    editor.menuAction('object-actions', 'Send to back');
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), postEdit('v3', 'sendToBack', 0, { shape: 1 }));
});

test('Slides uses acknowledged transform bounds and keeps text and transforms in one history', async t => {
    const undoReply = Promise.withResolvers();
    const redoReply = Promise.withResolvers();
    const withText = version => identifiedRevision(version, [[256, 'Local title'], secondSlide, thirdSlide]);
    const moved = version => {
        const data = withText(version);
        data.deck.slides[0].shapes[0].x = .99999;
        return data;
    };
    const editor = await openEditor(t, [identifiedRevision('v1'), withText('v2'),
        proof(moved('v3')), () => undoReply.promise, () => redoReply.promise], { collaboration: true });
    const { byId, document } = editor;
    editor.edit(0, 'Local title');
    const object = document.querySelector('#canvas .selectable');
    object.focus();
    editor.key(object, 'ArrowRight');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'transform', 0, { shape: 1, x: 1 })]);

    byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v3'));
    assert.equal(byId('undo').disabled, false);
    assert.equal(byId('redo').disabled, false);
    assert.equal(editor.key(object, 'z', { ctrlKey: true, repeat: true }), false);
    byId('redo').click();
    assert.equal(editor.key(object, 'z', { ctrlKey: true, shiftKey: true, repeat: true }), false);
    await setImmediate();
    assert.equal(editor.requests.length, 4);
    assert.deepEqual(editor.values(), ['Local title']);

    undoReply.resolve(Response.json(proof(withText('v4'))));
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v4'));
    assert.deepEqual(editor.values(), ['Local title']);
    redoReply.resolve(Response.json(proof(moved('v5'))));
    await setImmediate();
    assert.equal(byId('redo').disabled, true);
});

for (const [result, reply] of [
    ['a conflict', conflict],
    ['an acknowledgement for the wrong shape', () => {
        const data = identifiedRevision('v4', [[256, 'Local title'], secondSlide, thirdSlide]);
        data.deck.slides[0].shapes[0].id = 6;
        return Response.json(data);
    }],
]) test(`Slides stops structural Undo after ${result}`, async t => {
    const pending = Promise.withResolvers();
    const saved = identifiedRevision('v2', [[256, 'Local title'], secondSlide, thirdSlide]);
    const moved = identifiedRevision('v3', [[256, 'Local title'], secondSlide, thirdSlide]);
    moved.deck.slides[0].shapes[0].x = 1;
    const editor = await openEditor(t, [identifiedRevision('v1'), saved, proof(moved), () => pending.promise], { collaboration: true });
    editor.edit(0, 'Local title');
    const object = editor.document.querySelector('#canvas .selectable');
    object.focus();
    editor.key(object, 'ArrowRight');
    await setImmediate();
    editor.byId('undo').click();
    await setImmediate();
    editor.byId('undo').click();
    editor.key(object, 'y', { ctrlKey: true, repeat: true });
    pending.resolve(reply());
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'transform', 0, { shape: 1, x: 1 }),
        restore('v3')]);
    assert.deepEqual(editor.values(), ['Local title']);
    assert.equal(editor.byId('redo').disabled, true);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides keeps Enter in the current text field and saves line breaks through undo and redo', async t => {
    const text = 'First\nSecond\n';
    const editor = await openEditor(t, [revision('v1'), revision('v2', [text, 'Detail', 'Footer', 'Another slide'])]);
    const field = editor.fields()[0];
    field.focus();
    assert.equal(editor.key(field, 'Enter'), true);
    assert.equal(editor.key(field, 'Enter', { shiftKey: true }), true);
    assert.equal(editor.document.activeElement, field);
    editor.edit(0, text);
    editor.byId('undo').click();
    assert.equal(editor.fields()[0].value, 'Title');
    editor.byId('redo').click();
    assert.equal(editor.fields()[0].parentElement.dataset.text, text);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, text))]);
    assert.equal(editor.fields()[0].value, text);
});

test('Slides activates a saved multiline placeholder in place and drags it by its new ID', async t => {
    const text = 'Title\nSecond line';
    const title = (version, id, value) => {
        const data = revision(version);
        data.deck.slides[0].shapes = [placeholderShape(-1, id, value), placeholderShape(-2)];
        return data;
    };
    const moved = title('v3', 7, text);
    moved.deck.slides[0].shapes[0].x += 10;
    const editor = await openEditor(t, [title('v1', -1, ''), title('v2', 7, text), moved]);
    const { document, requests } = editor;
    const { Event, PointerEvent } = document.defaultView;
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 100, height: 100 });
    const [field] = editor.fields();
    const box = field.closest('.shape');
    field.focus();
    field.value = text;
    field.dispatchEvent(new Event('input'));
    field.setSelectionRange(6, 9, 'backward');
    editor.save();
    await setImmediate();
    assert.equal(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd, field.selectionDirection], [6, 9, 'backward']);
    assert.ok(box.matches('.movable[data-selected]'));
    assert.equal(canvas.querySelectorAll('[data-handle="move"]').length, 1);
    objectClick(box, { shiftKey: true });
    assert.equal(canvas.querySelector('.object-frame'), null);
    const pointer = { pointerId: 1, bubbles: true, altKey: true, clientY: 10 };
    box.dispatchEvent(new PointerEvent('pointerdown', { ...pointer, clientX: 8 }));
    canvas.dispatchEvent(new PointerEvent('pointerup', { ...pointer, clientX: 18 }));
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', { ...change(0, text), shape: -1 }),
        postEdit('v2', 'transform', 0, { shape: 7, x: 17.5 })]);
});

test('Slides focuses the nearest editable paragraph on interior release and keeps edge clicks on the box', async t => {
    const data = revision('v1');
    data.deck.slides[0].shapes[0].paragraphs[2].readOnly = true;
    const editor = await openEditor(t, [data]);
    const canvas = editor.byId('canvas');
    const { PointerEvent, DOMRect } = editor.document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(0, 0, 200, 200);
    const [first, second] = editor.fields();
    first.getBoundingClientRect = () => new DOMRect(5, 15, 90, 10);
    second.getBoundingClientRect = () => new DOMRect(5, 25, 90, 10);
    const box = first.closest('.shape'), text = first.closest('.shape-text');
    for (const [target, clientY, expected] of [[text, 90, second], [text, 7, first], [box, 1, box]]) {
        const pointer = { pointerId: 1, bubbles: true, clientX: 50, clientY };
        target.dispatchEvent(new PointerEvent('pointerdown', pointer));
        assert.equal(editor.document.activeElement, box);
        canvas.dispatchEvent(new PointerEvent('pointerup', pointer));
        assert.equal(editor.document.activeElement, expected);
    }
    assert.deepEqual(editor.requests, [get]);
});

test('Slides snaps a moving edge or center and Alt clears the guides and snapping', async t => {
    const editor = await openEditor(t, [revision('v1')]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const { PointerEvent } = editor.document.defaultView;
    const object = canvas.querySelector('.shape');
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true,
    }));
    pointer(object, 'pointerdown', 5, 5);
    pointer(canvas, 'pointermove', 53, 17);
    assert.equal(object.style.left, '25%');
    assert.equal(canvas.querySelector('.alignment-guide[data-axis="x"]').style.left, '50%');
    editor.key(canvas, 'Alt', { altKey: true });
    assert.equal(object.style.left, '24%');
    assert.equal(canvas.querySelector('.alignment-guide'), null);
    pointer(canvas, 'pointercancel', 53, 17);
    assert.equal(object.style.left, '0%');
    assert.deepEqual(editor.requests, [get]);
});

test('Slides rotation previews around the center, cancels and supports snapping plus keyboard steps', async t => {
    const revisions = [0, 90, 75].map((rotation, i) => {
        const data = revision('v' + (i + 1));
        data.deck.slides[0].shapes[0].drawing = {
            geometry: 'rect', fill: '#de5432', strokeWidth: 0, canRotate: true, rotation,
        };
        return data;
    });
    const editor = await openEditor(t, revisions);
    const canvas = editor.byId('canvas');
    const { PointerEvent } = editor.document.defaultView;
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const shape = canvas.querySelector('.shape');
    shape.getBoundingClientRect = () => ({ left: 0, top: 0, width: 100, height: 100 });
    editor.fields()[0].click();
    const handle = () => canvas.querySelector('[data-handle="rotate"]');
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true, shiftKey: true,
    }));
    pointer(handle(), 'pointerdown', 50, -30);
    pointer(canvas, 'pointermove', 127, 53);
    assert.match(shape.style.transform, /rotate\(90deg\)/);
    pointer(canvas, 'pointercancel', 127, 53);
    assert.match(shape.style.transform, /rotate\(0deg\)/);
    assert.deepEqual(editor.requests, [get]);
    pointer(handle(), 'pointerdown', 50, -30);
    pointer(canvas, 'pointerup', 127, 53);
    await setImmediate();
    editor.key(handle(), 'ArrowLeft', { shiftKey: true });
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'rotate', 0, { shape: 1, rotation: 90 }),
        postEdit('v2', 'rotate', 0, { shape: 1, rotation: 75 })]);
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

test('Slides keeps the dragged position and existing canvas and thumbnails through text, move and insert saves', async t => {
    const original = identifiedRevision('v1');
    delete original.presenceScope;
    const picture = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jPscAAAAASUVORK5CYII=';
    original.deck.images = [picture];
    const placedPicture = { ...shape([]), id: 8, x: 45, drawing: { image: 0 } };
    original.deck.slides[0].shapes.push(placedPicture, placeholderShape(-2));
    original.deck.slides[1].shapes.push(placedPicture);
    const textSaved = structuredClone(original);
    textSaved.version = 'v2';
    textSaved.csrfToken = 'token-v2';
    textSaved.deck.slides[0].shapes[0].paragraphs[0].text = 'Edited title';
    const moved = structuredClone(textSaved);
    moved.version = 'v3';
    moved.csrfToken = 'token-v3';
    moved.deck.slides[0].shapes[0].x = 10.00001;
    const inserted = structuredClone(moved);
    inserted.version = 'v4';
    inserted.deck.slides[0].shapes.splice(2, 0, { ...shape(['']), id: 9 });
    const pendingText = Promise.withResolvers();
    const pendingMove = Promise.withResolvers();
    const editor = await openEditor(t, [original, () => pendingText.promise, () => pendingMove.promise, inserted],
        { observeThumbnails: true });
    const { document, byId, fields, thumbnailObserver } = editor;
    const canvas = byId('canvas');
    const rail = byId('thumbnails');
    const stage = canvas.parentElement;
    const [current, nearby, offscreen] = rail.children;
    thumbnailObserver.show(nearby, true);
    const currentPicture = current.querySelector('img');
    const nearbyPicture = nearby.querySelector('img');
    const canvasPicture = canvas.querySelector('img');
    const [box] = canvas.children;
    const [field, placeholder] = fields();
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    rail.scrollTop = 34;
    stage.scrollLeft = 52;
    stage.scrollTop = 18;

    editor.edit(0, 'Edited title');
    field.setSelectionRange(1, 4, 'backward');
    const { PointerEvent } = document.defaultView;
    const pointer = (target, type, clientX) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY: 15, pointerId: 1, button: 0, altKey: true, bubbles: true, cancelable: true,
    }));
    const handle = canvas.querySelector('[data-handle="move"]');
    pointer(handle, 'pointerdown', 5);
    pointer(canvas, 'pointermove', 25);
    pointer(canvas, 'pointerup', 25);
    await setImmediate();
    assert.equal(box.style.left, '10%');
    assert.equal(handle.parentElement.style.left, '10%');
    assert.equal(current.querySelector('.shape').style.left, '0%');
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Edited title'))]);

    pendingText.resolve(Response.json(textSaved));
    await setImmediate();
    assert.equal(box.style.left, '10%');
    assert.deepEqual(editor.requests.at(-1), postEdit('v2', 'transform', 0, { shape: 1, x: 10 }));
    pendingMove.resolve(Response.json(proof(moved)));
    await setImmediate();
    assert.equal(canvas.firstElementChild, box);
    assert.equal(canvas.querySelector('[data-handle="move"]'), handle);
    assert.equal(document.activeElement, handle);
    assert.equal(parseFloat(box.style.left), 10.00001);
    assert.equal(current.querySelector('.shape').style.left, box.style.left);
    assert.equal(byId('undo').disabled, false);

    byId('insert-text-box').focus();
    byId('insert-text-box').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), chained(postEdit('v3', 'insertShape', 0, { type: 'textBox' })));
    assert.deepEqual([...rail.children], [current, nearby, offscreen]);
    assert.equal(current.querySelector('img'), currentPicture);
    assert.equal(nearby.querySelector('img'), nearbyPicture);
    assert.equal(offscreen.querySelector('.shape'), null);
    assert.equal(canvas.querySelector('img'), canvasPicture);
    assert.deepEqual(fields(), [field, document.activeElement, placeholder]);
    assert.equal(document.activeElement.getAttribute('aria-label'), 'Text box 3, paragraph 1');
    assert.equal(placeholder.getAttribute('aria-label'), 'Body');
    assert.deepEqual([field.selectionStart, field.selectionEnd, field.selectionDirection], [1, 4, 'backward']);
    assert.deepEqual([rail.scrollTop, stage.scrollLeft, stage.scrollTop], [34, 52, 18]);
    const insertedField = document.activeElement;
    assert.equal(editor.key(insertedField, 'Enter'), true);
    assert.equal(document.activeElement, insertedField);
});

test('moving past the other comparison column updates both labels without replacing either field', async t => {
    const pair = (version, x) => {
        const data = identifiedRevision(version);
        data.deck.slides[0].shapes = [
            { ...shape(['One']), placeholder: 'Content', x },
            { ...shape(['Two']), placeholder: 'Content', id: 2, x: 0.5 },
        ];
        return data;
    };
    const editor = await openEditor(t, [pair('v1', 0), proof(pair('v2', 1)), proof(pair('v3', 0))], { collaboration: true });
    const fields = editor.fields();
    const labels = () => fields.map(field => field.getAttribute('aria-label'));
    assert.deepEqual(labels(), ['Left content', 'Right content']);
    editor.key(editor.byId('canvas').querySelector('.shape'), 'ArrowRight');
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), postEdit('v1', 'transform', 0, { shape: 1, x: 1 }));
    assert.deepEqual(editor.fields(), fields);
    assert.deepEqual(labels(), ['Right content', 'Left content']);
    assert.equal(editor.byId('undo').disabled, false);
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.fields(), fields);
    assert.deepEqual(labels(), ['Left content', 'Right content']);
});

test('Slides installs additional server changes returned with an object move', async t => {
    const saved = revision('v2', ['Updated title', 'Detail', 'Footer', 'Updated second slide']);
    saved.deck.slides[0].shapes[0].x = 1;
    saved.canEdit = false;
    const editor = await openEditor(t, [revision('v1'), saved]);
    const canvas = editor.byId('canvas');
    editor.key(canvas.querySelector('.shape'), 'ArrowRight');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'transform', 0, { shape: 1, x: 1 })]);
    assert.equal(canvas.querySelector('.shape').style.left, '1%');
    assert.equal(canvas.querySelector('.shape p').textContent, 'Updated title');
    assert.equal(editor.thumbnail(1), 'Updated second slide');
    assert.equal(editor.fields().length, 0);
    assert.equal(editor.byId('save-status').textContent, 'Read-only');
});

const firstPosition = { shape: 1, x: 10, y: 20 };
const secondPosition = { shape: 8, x: 45, y: 36 };

function multiObjectRevision(version, first = firstPosition, second = secondPosition) {
    const data = identifiedRevision(version);
    delete data.presenceScope;
    const objects = data.deck.slides[0].shapes;
    Object.assign(objects[0], { x: first.x, y: first.y, width: 20, height: 14 });
    objects.push({ ...shape([]), id: 8, x: second.x, y: second.y, width: 30, height: 22 });
    return data;
}

function objectClick(target, modifiers) {
    target.dispatchEvent(new target.ownerDocument.defaultView.MouseEvent('click', {
        bubbles: true, cancelable: true, ...modifiers,
    }));
}

function selectTwoObjects(editor) {
    const [first, second] = editor.byId('canvas').querySelectorAll('.selectable');
    first.click();
    objectClick(second, { shiftKey: true });
    return [first, second];
}

function hyperlinkRevision(version, link, text = 'First slide') {
    const data = multiObjectRevision(version);
    const [object] = data.deck.slides[0].shapes;
    Object.assign(object, { canEditLink: true, link });
    object.paragraphs[0].text = text;
    return data;
}

test('Slides hyperlinks save pending text first, retain the text selection and support undo and removal', async t => {
    const text = 'Draft text';
    const url = 'https://example.org/a%20b?name=me@example.org#details';
    const editor = await openEditor(t, [hyperlinkRevision('v1'), hyperlinkRevision('v2', undefined, text),
        proof(hyperlinkRevision('v3', url, text)), proof(hyperlinkRevision('v4', undefined, text)),
        proof(hyperlinkRevision('v5', url, text)), proof(hyperlinkRevision('v6', undefined, text))]);
    const { byId, document, key, requests } = editor;
    const button = byId('slide-link'), dialog = byId('slide-link-dialog');
    assert.match(slideCommands(document).reason(button), /Select one editable/);
    editor.edit(0, text);
    const field = editor.fields()[0];
    field.focus();
    field.setSelectionRange(1, 5, 'backward');
    assert.ok(slideCommands(document).suggested.includes(button));
    assert.equal(key(field, 'k', { ctrlKey: true }), false);
    assert.ok(dialog.open && dialog.hasAttribute('data-editor-panel'));
    assert.equal(document.activeElement, byId('slide-link-url'));
    assert.match(dialog.textContent, /whole object/);
    assert.ok(byId('slide-link-actions').hidden);
    key(document.activeElement, 'Escape');
    assert.equal(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [1, 5]);
    button.click();
    editor.input('slide-link-url', url);
    dialog.querySelector('[value="apply"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', change(0, text)), postEdit('v2', 'setHyperlink', 0, { shape: 1, text: url })]);
    assert.equal(dialog.open, false);
    const restored = editor.fields()[0];
    assert.equal(document.activeElement, restored);
    assert.deepEqual([restored.value, restored.selectionStart, restored.selectionEnd, restored.selectionDirection],
        [text, 1, 5, 'backward']);
    byId('undo').click();
    await setImmediate();
    assert.equal(button.classList.contains('has-link'), false);
    byId('redo').click();
    await setImmediate();
    assert.ok(button.classList.contains('has-link'));
    button.click();
    assert.equal(byId('slide-link-url').value, url);
    assert.equal(byId('slide-link-actions').hidden, false);
    const open = byId('slide-link-open');
    assert.deepEqual([open.href, open.target, open.rel], [url, '_blank', 'noopener noreferrer']);
    dialog.querySelector('[value="remove"]').click();
    await setImmediate();
    assert.deepEqual(requests.slice(3), [restore('v3'), restore('v4'), chained(postEdit('v5', 'removeHyperlink', 0, { shape: 1 }))]);
    assert.equal(button.classList.contains('has-link'), false);
});

test('Slides hyperlink shortcuts follow the command scheme and respect selection, other inputs and IME', async t => {
    const editor = await openEditor(t, [hyperlinkRevision('v1')]);
    const { byId, key, document } = editor;
    const window = document.defaultView;
    const button = byId('slide-link'), dialog = byId('slide-link-dialog');
    const [first, second] = byId('canvas').querySelectorAll('.selectable');
    const field = editor.fields()[0];
    field.focus();
    for (const target of [byId('font-size'), byId('find-text'), byId('notes-text'), second])
        assert.ok(key(target, 'k', { ctrlKey: true }));
    for (const modifier of ['altKey', 'shiftKey', 'isComposing'])
        assert.ok(key(field, 'k', { ctrlKey: true, [modifier]: true }));
    field.dispatchEvent(new window.Event('compositionstart'));
    assert.ok(key(field, 'k', { metaKey: true }));
    field.dispatchEvent(new window.Event('compositionend'));
    assert.equal(dialog.open, false);
    window.eval(await readAsset('editor-commands.js'));
    const palette = byId('editor-command-panel');
    const search = palette.querySelector('[role="combobox"]');
    field.setSelectionRange(2, 6);
    assert.equal(key(field, 'q', { altKey: true }), false);
    palette.querySelector('[data-scheme="modern"]').click();
    assert.match(button.title, /Ctrl\+Shift\+K/);
    assert.equal(button.getAttribute('aria-keyshortcuts'), 'Control+Shift+k Meta+Shift+k');
    search.value = 'hyperlink';
    search.dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.match(palette.querySelector('[role="option"]').textContent, /Insert or edit hyperlink/);
    key(search, 'Enter');
    assert.ok(dialog.open);
    dialog.close();
    assert.equal(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 6]);
    first.focus();
    assert.equal(key(first, 'k', { metaKey: true }), false);
    assert.ok(palette.open);
    assert.equal(dialog.open, false);
    key(search, 'Escape');
    assert.equal(key(first, 'K', { metaKey: true, shiftKey: true }), false);
    assert.ok(dialog.open);
    assert.ok(key(document.activeElement, 'K', { metaKey: true, shiftKey: true }));
    dialog.close();
    assert.equal(document.activeElement, first);
    objectClick(second, { shiftKey: true });
    assert.ok(button.disabled);
    assert.ok(key(first, 'K', { metaKey: true, shiftKey: true }));
    second.click();
    assert.ok(button.disabled);
    assert.deepEqual(editor.requests, [get]);
});

test('Slides hyperlinks reject unsafe targets on entry and only activate saved web links during presentation', async t => {
    const unsafe = ['javascript:alert(1)', 'data:text/html,test', 'mailto:me@example.org', '//example.org', 'https:///example.org',
        'http://user:pass@example.org', 'https://@example.org', 'https://example.org\\@evil.test', 'https://example.org/%xx',
        'https://example.org/a b', 'https://example.org/\u202e', 'https://example.org/' + 'a'.repeat(4096)];
    const url = 'http://example.org/';
    const data = hyperlinkRevision('v1', unsafe[0]);
    const shapes = data.deck.slides[0].shapes;
    Object.assign(shapes[1], { link: url, canEditLink: true });
    unsafe.slice(1).forEach((link, index) => shapes.push({ ...shape([]), id: 20 + index, link }));
    const { byId, document, input, requests } = await openEditor(t, [data]);
    const dialog = byId('slide-link-dialog');
    byId('canvas').querySelector('.shape').click();
    byId('slide-link').click();
    assert.equal(byId('slide-link-open').hasAttribute('href'), false);
    for (const value of unsafe) {
        input('slide-link-url', value);
        dialog.querySelector('[value="apply"]').click();
        assert.match(dialog.querySelector('.dialog-error').textContent, /HTTP or HTTPS/);
    }
    dialog.close();
    assert.equal(document.querySelector('.shape[href]'), null);
    byId('present').click();
    const links = document.querySelectorAll('.shape[href]');
    assert.equal(links.length, 1);
    const [link] = links;
    assert.deepEqual([link.tagName, link.href, link.target, link.rel], ['A', url, '_blank', 'noopener noreferrer']);
    byId('exit').click();
    assert.equal(document.querySelector('.shape[href]'), null);
    assert.deepEqual(requests, [get]);
});

test('Slides keeps a changed hyperlink bound to its original object and offers recovery on conflict', async t => {
    const editor = await openEditor(t, [hyperlinkRevision('v1', 'https://old.example/'), conflict()]);
    const { byId, requests } = editor;
    const [first, second] = byId('canvas').querySelectorAll('.selectable');
    first.click();
    byId('slide-link').click();
    const dialog = byId('slide-link-dialog');
    const apply = dialog.querySelector('[value="apply"]');
    const text = 'https://new.example/';
    editor.input('slide-link-url', text);
    assert.ok(unloadBlocked(editor));
    assert.ok(byId('slide-link-actions').hidden);
    second.click();
    apply.click();
    assert.match(dialog.querySelector('.dialog-error').textContent, /selection changed/i);
    assert.deepEqual(requests, [get]);
    first.click();
    apply.click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'setHyperlink', 0, { shape: 1, text })]);
    assert.ok(dialog.open && apply.disabled);
    dialog.querySelector('[aria-controls="editor-recovery"]').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.ok(local.value.includes(text));
    assert.ok(original.value.includes('https://old.example/'));
});

test('Slides toggles objects across text, keyboard focus and the slide background', async t => {
    const data = multiObjectRevision('v1');
    const slides = data.deck.slides;
    slides[0].shapes.push({
        ...shape([]), id: 12, groupPath: [11], groupMatrix: { a: 1, b: 0, c: 0, d: 1 },
        groupTransform: { canMove: true, canResize: false },
    }, { ...shape([]), id: 13, chart: {} });
    const editor = await openEditor(t, [data]);
    const { byId, document, key } = editor;
    const canvas = byId('canvas');
    const [first, second, grouped, chart] = canvas.querySelectorAll('.shape');
    const field = first.querySelector('textarea');
    const selected = () => [...canvas.querySelectorAll('[data-selected]')];
    second.click();
    objectClick(field, { ctrlKey: true });
    assert.deepEqual(selected(), [first, second]);
    assert.equal(document.activeElement, first);
    assert.equal(field.readOnly, true);
    assert.match(byId('object-selection-hint').textContent, /Shift\+Space/);
    assert.equal(byId('object-selection-count').textContent, '2 selected');
    assert.equal(byId('align-objects').disabled, false);
    assert.equal(byId('paragraph-tools').hidden, false);
    assert.equal(byId('bold').disabled, true);
    assert.equal(byId('object-actions').disabled, true);
    assert.deepEqual([...canvas.querySelectorAll('.object-handle')].map(button => button.dataset.handle), ['move']);
    objectClick(grouped, { shiftKey: true });
    objectClick(chart, { shiftKey: true });
    assert.deepEqual(selected(), [first, second]);
    key(first, 'Delete');
    key(first, 'Enter');
    assert.deepEqual(editor.requests, [get]);

    field.click();
    assert.deepEqual(selected(), [first]);
    assert.equal(field.readOnly, false);
    assert.equal(byId('bold').disabled, false);
    second.focus();
    key(second, ' ', { shiftKey: true });
    assert.deepEqual(selected(), [first, second]);
    key(second, ' ', { shiftKey: true });
    assert.deepEqual(selected(), [first]);
    key(second, ' ', { shiftKey: true });
    byId('align-objects').focus();
    key(byId('align-objects'), 'Escape');
    key(document.activeElement, 'Escape');
    assert.deepEqual(selected(), []);
    assert.equal(byId('align-objects').disabled, true);
    assert.equal(byId('object-selection-count').textContent, '');
    selectTwoObjects(editor);
    canvas.click();
    assert.deepEqual(selected(), []);
    selectTwoObjects(editor);
    byId('next').click();
    assert.deepEqual(selected(), []);
});

test('Slides keeps the single table cell range and includes a movable table by object selection', async t => {
    const data = multiObjectRevision('v1');
    const table = { canEdit: true, columns: [10, 20], rows: [
        { height: 22, cells: [
            { column: 0, rowSpan: 1, colSpan: 1, text: 'First' },
            { column: 1, rowSpan: 1, colSpan: 1, text: 'Second' },
        ] },
    ] };
    data.deck.slides[0].shapes[1].table = table;
    data.deck.slides[0].shapes.push({ ...shape([]), id: 9, table: { ...table, textOnly: true } });
    const editor = await openEditor(t, [data]);
    const { byId, document } = editor;
    const [first, movable, textOnly] = byId('canvas').querySelectorAll('.shape');
    const cells = movable.querySelectorAll('td');
    first.querySelector('textarea').focus();
    assert.equal(byId('bold').disabled, false);
    assert.equal(byId('table-tools-button').disabled, true);
    assert.equal(byId('table-tools').hidden, true);
    cells[0].click();
    assert.equal(byId('bold').disabled, false);
    assert.equal(byId('table-tools-button').disabled, false);
    objectClick(cells[1], { shiftKey: true });
    assert.equal(byId('table-position').textContent, 'Rows 1 to 1, columns 1 to 2');
    objectClick(first, { shiftKey: true });
    assert.equal(byId('bold').disabled, true);
    assert.equal(byId('table-tools-button').disabled, true);
    assert.equal(byId('table-tools').hidden, true);
    objectClick(textOnly, { ctrlKey: true });
    assert.equal(byId('canvas').querySelectorAll('[data-selected]').length, 2);
    cells[1].click();
    assert.equal(byId('table-tools-button').disabled, false);
    assert.equal(editor.openTableTools(), true);
    assert.equal(byId('table-tools').hidden, false);
    assert.equal(byId('table-position').textContent, 'Row 1, column 2');

    // The event's cell is the edit target even if a different cell was active.
    cells[0].dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    assert.equal(byId('cell-dialog'), null);
    assert.equal(byId('cell-text').parentElement, cells[0]);
    assert.equal(byId('cell-text').getAttribute('aria-label'), 'Cell text, row 1, column 1');
    assert.equal(byId('cell-text').value, 'First');
    editor.key(byId('cell-text'), 'Escape');
    assert.equal(document.activeElement, cells[0]);
    cells[1].focus();
    editor.key(cells[1], 'Enter');
    assert.equal(byId('cell-text').parentElement, cells[1]);
    assert.equal(byId('cell-text').getAttribute('aria-label'), 'Cell text, row 1, column 2');
    assert.equal(byId('cell-text').value, 'Second');
});

test('Slides leaves navigation keys available to toolbar controls and presentation', async t => {
    const editor = await openEditor(t, [multiObjectRevision('v1')]);
    const { byId, key } = editor;
    const canvas = byId('canvas');
    const toolbar = editor.document.querySelector('.editor-toolbar[data-editor="slides"]');
    assert.equal(byId('table-tools').parentElement, toolbar);
    const [, second] = selectTwoObjects(editor);
    assert.equal(key(byId('duplicate-slide'), 'ArrowRight'), false);
    assert.equal(editor.document.activeElement, byId('slide-actions'));
    assert.equal(key(byId('slide-actions'), 'End'), false);
    assert.equal(editor.document.activeElement, byId('find'));
    assert.equal(canvas.getAttribute('aria-label'), 'Slide 1');
    assert.ok(second.hasAttribute('data-selected'));

    byId('present').click();
    assert.equal(editor.document.activeElement, canvas);
    assert.equal(key(canvas, 'Tab', { shiftKey: true }), false);
    assert.equal(editor.document.activeElement, byId('exit'));
    key(byId('next'), 'ArrowRight');
    assert.equal(canvas.getAttribute('aria-label'), 'Slide 2');
    key(byId('previous'), 'Escape');
    assert.equal(editor.document.body.classList.contains('presenting'), false);
    assert.equal(editor.document.activeElement, byId('present'));
});

test('Slides keeps permanent toolbar controls in place and disables inapplicable actions', async t => {
    const withTextBox = revision('v2');
    withTextBox.deck.slides[0].shapes.push({ ...shape(['']), id: 9, textBox: true });
    const withRect = revision('v3');
    withRect.deck.slides[0].shapes.push({ ...shape(['']), id: 9, textBox: true }, { ...shape([]), id: 10 });
    const editor = await openEditor(t, [revision('v1'), withTextBox, withRect]);
    const { byId, document, fields } = editor;

    for (const id of ['bold', 'object-actions', 'align-objects']) {
        assert.equal(byId(id).closest('[hidden]'), null);
        assert.equal(byId(id).disabled, true);
    }
    const [field] = fields();
    field.focus();
    field.setSelectionRange(1, 3);
    assert.equal(byId('bold').disabled, false);
    assert.equal(byId('object-actions').disabled, false);
    assert.equal(byId('align-objects').disabled, true);
    assert.equal(byId('table-tools-button').disabled, true);
    assert.equal(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [1, 3]);
    assert.equal(byId('position').value, 'Slide 1 of 2');

    byId('insert-text-box').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), postEdit('v1', 'insertShape', 0, { type: 'textBox' }));
    assert.equal(document.activeElement, fields().at(-1));
    assert.equal(document.activeElement.value, '');

    byId('insert-shape').click();
    const shapeMenu = byId('slide-shape-menu');
    assert.ok(shapeMenu);
    const items = slideMenuItems(document);
    assert.deepEqual([...items.keys()], [
        ...['Text box', 'Rectangle', 'Rounded rectangle', 'Ellipse', 'Triangle', 'Diamond', 'Right arrow',
            'Line', 'Line arrow', 'Double arrow'].flatMap(label => [label, 'Draw ' + label.toLowerCase()]),
        'Customize shape…',
    ]);
    items.get('Rectangle').click();
    await setImmediate();
    assert.equal(byId('shape-dialog').open, false);
    assert.deepEqual(editor.requests.at(-1), postEdit('v2', 'insertShape', 0, { type: 'rect', color: '#F0AF96' }));
    assert.equal(document.activeElement, byId('canvas').querySelector('.shape[data-selected]'));

    byId('next').click();
    assert.equal(byId('bold').disabled, true);
    assert.equal(byId('object-actions').disabled, true);
    assert.equal(byId('position').value, 'Slide 2 of 2');
});

function drawingRevision(version, bounds) {
    const data = revision(version);
    Object.assign(data.deck, { width: 800, height: 400 });
    if (bounds) data.deck.slides[0].shapes.push({ ...shape(['']), id: 2, ...bounds });
    return data;
}

function drawingPointer(editor) {
    const canvas = editor.byId('canvas');
    const { DOMRect, PointerEvent } = editor.document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(-100, 20, 1600, 800);
    return (type, clientX, clientY, pointerId = 1, target = canvas) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId, button: 0, bubbles: true, cancelable: true,
    }));
}

function lineRevision(version, bounds = {}, style = {}) {
    const data = identifiedRevision(version, [firstSlide]);
    delete data.presenceScope;
    const drawing = { geometry: 'line', rotation: 0, stroke: '#123456', strokeWidth: 2,
        canCopyLine: true, canEditLineStyle: true, canEditLineEndpoints: true, ...style };
    data.deck.slides[0].shapes = [{ ...shape([]), id: 5, x: 10, y: 20, height: 0, ...bounds, drawing }];
    return data;
}

test('Slides inserts a line from the palette and anchors line style to its toolbar trigger', async t => {
    const data = identifiedRevision('v1', [firstSlide]);
    delete data.presenceScope;
    const saved = identifiedRevision('v2', [firstSlide]);
    delete saved.presenceScope;
    saved.deck.slides[0].shapes.push(lineRevision('v2', {}, { stroke: null }).deck.slides[0].shapes[0]);
    const { byId, document, key, requests } = await openEditor(t, [data, proof(saved)]);
    const { command } = slideCommands(document);
    assert.ok(command('insert-line') && command('insert-lineDoubleArrow'));
    command('insert-lineArrow').run();
    await setImmediate();
    document.defaultView.CellBridgeRibbon.select('Shape');
    const trigger = byId('line-style');
    trigger.getBoundingClientRect = () => new document.defaultView.DOMRect(80, 20, 120, 32);
    trigger.click();
    const dialog = byId('line-style-dialog');
    assert.ok(dialog.open && dialog.hasAttribute('data-editor-panel'));
    assert.equal(trigger.getAttribute('aria-expanded'), 'true');
    assert.equal(dialog.style.top, '57px');
    const outline = document.querySelector('[data-command-ref="slidePaint-shapeOutline"]');
    outline.focus();
    assert.equal(dialog.open, false);
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assert.equal(document.activeElement, outline);
    assert.equal(key(outline, 'ArrowDown'), false);
    await setImmediate();
    assert.equal(outline.getAttribute('aria-expanded'), 'true');
    assert.ok(byId('slide-paint-tools').contains(document.activeElement));
    key(document.activeElement, 'Escape');
    assert.ok(document.activeElement.matches('#canvas .shape-line[data-selected]'));
    trigger.focus();
    key(trigger, 'ArrowDown');
    assert.equal(document.activeElement, dialog.querySelector('[name="width"]'));
    key(document.activeElement, 'Escape');
    assert.equal(dialog.open, false);
    assert.ok(document.activeElement.matches('#canvas .shape-line[data-selected]'));
    trigger.click();
    assert.match(byId('line-color-hint').textContent, /no color/);
    dialog.querySelector('[value="apply"]').click();
    assert.equal(dialog.open, false);
    assert.deepEqual(requests, [get, postEdit('v1', 'insertShape', 0, { type: 'lineArrow' })]);
});

test('Slides styles a flat line from the selection, preserving custom dashes until explicitly replaced', async t => {
    const custom = { customDash: [4, 2], head: 'diamond' };
    const styled = { ...custom, strokeWidth: 0, tail: 'stealth' };
    const preset = { strokeWidth: 3.5, dash: 'lgDashDot', head: 'none', tail: 'oval' };
    const editor = await openEditor(t, [lineRevision('v1', {}, custom), proof(lineRevision('v2', {}, styled)),
        proof(lineRevision('v3', {}, preset)), proof(lineRevision('v4', {}, { ...preset, stroke: '#107349' }))]);
    const { byId, document, key, requests } = editor;
    const canvas = byId('canvas'), dialog = byId('line-style-dialog');
    const line = () => canvas.querySelector('.shape-line');
    const fields = dialog.querySelector('form').elements;
    const apply = dialog.querySelector('[value="apply"]');
    line().getBoundingClientRect = () => new document.defaultView.DOMRect(50, 20, 200, 0);
    line().focus();
    assert.equal(byId('line-style').hidden, false);
    assert.ok(slideCommands(document).suggested.includes(byId('line-style')));
    assert.equal(document.querySelector('[data-slide-paint="shapeFill"]').disabled, true);
    assert.equal(key(line(), 'Enter'), false);
    assert.ok(dialog.open);
    assert.equal(dialog.style.left, '255px');
    assert.equal(document.activeElement, fields.width);
    assert.equal(fields.dash.value, '');
    assert.equal(fields.head.value, 'diamond');
    assert.equal(fields.tail.value, 'none');
    assert.equal(byId('line-style-sample').querySelector('line').getAttribute('stroke-dasharray'), '8 4');
    for (const invalid of [-1, 1585]) {
        fields.width.value = invalid;
        apply.click();
        assert.equal(dialog.open, true);
        assert.deepEqual(requests, [get]);
    }
    fields.width.value = '0';
    fields.tail.value = 'stealth';
    fields.tail.dispatchEvent(new document.defaultView.Event('input', { bubbles: true }));
    assert.equal(unloadBlocked(editor), true);
    apply.click();
    await setImmediate();
    assert.equal(dialog.open, false);
    assert.equal(document.activeElement, line());
    assert.equal(line().querySelector('line').getAttribute('stroke-width'), '0');
    assert.ok(line().querySelector('.line-hit'));
    rightClick(line().querySelector('.line-hit'));
    const items = slideMenuItems(document);
    assert.equal(items.has('Shape fill…'), false);
    assert.ok(items.has('Shape outline…'));
    items.get('Line style…').click();
    fields.width.value = '3.5';
    fields.head.value = 'none';
    fields.tail.value = 'oval';
    fields.dash.value = 'lgDashDot';
    apply.click();
    await setImmediate();
    assert.equal(line().querySelector('line').getAttribute('stroke-dasharray'), '28 10.5 3.5 10.5');
    assert.equal(line().querySelectorAll('marker').length, 1);
    document.querySelector('[data-slide-paint="shapeOutline"]').click();
    byId('slide-paint-tools').querySelector('[data-color="#107349"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'lineStyle', 0, { shape: 5, lineStyle: { width: 0, tail: 'stealth' } }),
        chained(postEdit('v2', 'lineStyle', 0, { shape: 5,
            lineStyle: { width: 3.5, head: 'none', tail: 'oval', dash: 'lgDashDot' } })),
        chained(postEdit('v3', 'shapeOutline', 0, { shape: 5, color: '#107349' })),
    ]);
});

test('Slides edits shape outlines without offering arrows or duplicating the color command', async t => {
    const shapeStyle = { geometry: 'rect', canCopyLine: false, canEditLineEndpoints: false };
    const first = lineRevision('v1', { height: 50 }, shapeStyle);
    const saved = lineRevision('v2', { height: 50 }, { ...shapeStyle, strokeWidth: 3, dash: 'dot' });
    const { document, byId, requests } = await openEditor(t, [first, proof(saved)]);
    const box = byId('canvas').querySelector('.shape');
    box.focus();
    assert.match(byId('line-style').textContent, /Outline style/);
    rightClick(box);
    const items = slideMenuItems(document);
    assert.ok(items.has('Shape fill…') && items.has('Shape outline…'));
    assert.equal(document.querySelectorAll('[role=menuitem][aria-label="Shape outline…"]').length, 1);
    items.get('Outline style…').click();
    const dialog = byId('line-style-dialog');
    assert.equal(dialog.open, true);
    assert.equal(byId('line-arrowheads').hidden, true);
    const fields = dialog.querySelector('form').elements;
    fields.width.value = '3';
    fields.dash.value = 'dot';
    dialog.querySelector('[value="apply"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'lineStyle', 0,
        { shape: 5, lineStyle: { width: 3, dash: 'dot' } })]);
});

test('Slides respects separate line permissions and rejects collapsing the final extent', async t => {
    const data = lineRevision('v1', { width: 0, height: 50 }, { canEditLineStyle: false });
    const copy = lineRevision('v2', { width: 0, height: 50 }, { canEditLineStyle: false });
    copy.deck.slides[0].shapes.push({ ...copy.deck.slides[0].shapes[0], id: 9, x: 22 });
    const { byId, document, key, requests } = await openEditor(t, [data, copy]);
    const line = byId('canvas').querySelector('.shape-line');
    line.focus();
    assert.equal(byId('line-style').hidden, true);
    assert.equal(document.querySelector('[data-slide-paint="shapeOutline"]').disabled, true);
    assert.ok(line.querySelector('.line-hit'));
    document.defaultView.CellBridgeRibbon.commands.get('object-bounds').execute();
    const dialog = byId('object-bounds-dialog');
    dialog.querySelector('[name="height"]').value = '0';
    dialog.querySelector('[value="apply"]').click();
    assert.match(dialog.querySelector('.dialog-error').textContent, /at least one positive/);
    dialog.querySelector('[value="cancel"]').click();
    assert.equal(key(line, 'd', { ctrlKey: true }), false);
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'copyObject', 0, { shape: 5 })]);
    assert.equal(document.activeElement, byId('canvas').querySelectorAll('.shape-line')[1]);
});

test('Slides moves a horizontal line by its stroke and resizes either dimension through zero', async t => {
    const editor = await openEditor(t, [lineRevision('v1'), proof(lineRevision('v2', { y: 30 })),
        proof(lineRevision('v3', { y: 30, height: 10 })), proof(lineRevision('v4', { y: 30, width: 0, height: 10 })),
        proof(lineRevision('v5', { y: 30, width: 0, height: 11 }))]);
    const { byId, document, requests, key } = editor;
    const canvas = byId('canvas');
    const line = () => canvas.querySelector('.shape-line');
    const end = () => canvas.querySelector('[aria-label="Resize line end"]');
    const { DOMRect, PointerEvent } = document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(0, 0, 200, 200);
    const pointer = (target, type, clientY) => target.dispatchEvent(new PointerEvent(type, {
        pointerId: 2, clientX: 120, clientY, button: 0, bubbles: true, cancelable: true, altKey: true,
    }));
    assert.equal(pointer(line().querySelector('.line-hit'), 'pointerdown', 40), false);
    pointer(canvas, 'pointerup', 60);
    await setImmediate();
    assert.equal(line().style.top, '30%');
    assert.equal(canvas.querySelectorAll('.object-handle').length, 3);
    pointer(end(), 'pointerdown', 60);
    pointer(canvas, 'pointermove', 80);
    assert.equal(line().querySelector('line').getAttribute('y2'), '10');
    pointer(canvas, 'pointerup', 80);
    await setImmediate();
    document.defaultView.CellBridgeRibbon.commands.get('object-bounds').execute();
    const dialog = byId('object-bounds-dialog');
    dialog.querySelector('[name="width"]').value = '0';
    dialog.querySelector('[value="apply"]').click();
    await setImmediate();
    assert.equal(line().querySelector('.line-hit').getAttribute('x2'), '0');
    assert.equal(byId('thumbnails').querySelector('.line-hit'), null);
    key(end(), 'ArrowDown');
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'transform', 0, { shape: 5, y: 30 }),
        chained(postEdit('v2', 'lineEndpoint', 0, { shape: 5, lineEndpoint: { end: 'end', x: 60, y: 40 } })),
        chained(postEdit('v3', 'transform', 0, { shape: 5, width: 0 })),
        chained(postEdit('v4', 'lineEndpoint', 0, { shape: 5, lineEndpoint: { end: 'end', x: 10, y: 41 } })),
    ]);
});

test('Slides resizes a constrained line along its original axis with pointer and keyboard handles', async t => {
    const initial = { x: 30, y: 20, width: 20 };
    const dragged = { x: 27.5, y: 17.5, width: 25 };
    const nudged = { x: 27, y: 18, width: 26 };
    const drawing = { rotation: 90, flipHorizontal: true, canEditLineEndpoints: false, canResizeLineAlongAxis: true };
    const { byId, document, key, requests } = await openEditor(t, [lineRevision('v1', initial, drawing),
        proof(lineRevision('v2', dragged, drawing)), proof(lineRevision('v3', nudged, drawing))]);
    const canvas = byId('canvas');
    const { DOMRect, PointerEvent } = document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(0, 0, 100, 100);
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 5, button: 0, bubbles: true, cancelable: true,
    }));
    const line = () => canvas.querySelector('.shape-line');
    const handle = end => canvas.querySelector(`[data-handle="line-${end}"]`);
    line().focus();
    assert.equal(canvas.querySelector('[data-handle="rotate"]'), null);
    assert.equal(handle('start').style.left, '100%');
    assert.equal(handle('end').style.left, '0%');

    pointer(handle('end'), 'pointerdown', 40, 10);
    pointer(canvas, 'pointerup', 65, 35);
    assert.deepEqual(requests, [get]);

    pointer(handle('end'), 'pointerdown', 40, 10);
    pointer(canvas, 'pointermove', 65, 5);
    assert.equal(line().querySelector('line').getAttribute('x2'), '25');
    assert.equal(line().querySelector('line').getAttribute('y2'), '0');
    pointer(canvas, 'pointerup', 65, 5);
    await setImmediate();
    key(handle('start'), 'ArrowDown');
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { shape: 5, ...dragged }),
        chained(postEdit('v2', 'transform', 0, { shape: 5, ...nudged }))]);
});

test('Slides endpoint handles cross both axes at zoom and preserve arrow identity through undo and redo', async t => {
    const initial = { x: 30, y: 35, width: 30, height: 10 };
    const placed = { x: 62.5, y: 42.5, width: 0, height: 25 };
    const drawing = { rotation: 90, flipHorizontal: true, head: 'triangle', tail: 'oval' };
    const edited = { ...drawing, flipVertical: true };
    const { byId, document, requests } = await openEditor(t, [lineRevision('v1', initial, drawing),
        proof(lineRevision('v2', placed, edited)), proof(lineRevision('v3', initial, drawing)),
        proof(lineRevision('v4', placed, edited))]);
    const canvas = byId('canvas');
    const { DOMRect, PointerEvent } = document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(80, 40, 350, 240);
    const pointer = (target, type, x, y) => target.dispatchEvent(new PointerEvent(type, {
        pointerId: 7, clientX: 80 + x * 3.5, clientY: 40 + y * 2.4, button: 0, bubbles: true, cancelable: true,
    }));
    const line = () => canvas.querySelector('.shape-line');
    const handle = end => canvas.querySelector(`[data-handle="line-${end}"]`);
    const point = end => {
        const { style } = canvas.querySelector('.object-frame');
        const w = parseFloat(style.width), h = parseFloat(style.height);
        const { left, top } = handle(end).style;
        const x = w * (parseFloat(left) / 100 - .5), y = h * (parseFloat(top) / 100 - .5);
        assert.equal(style.transform, 'rotate(90deg)');
        return [parseFloat(style.left) + w / 2 - y, parseFloat(style.top) + h / 2 + x];
    };
    function checkPoint(end, x, y) {
        const actual = point(end);
        assert.ok(Math.hypot(actual[0] - x, actual[1] - y) < 1 / 12700, `${end}: ${actual} vs ${[x, y]}`);
    }

    line().focus();
    const shaft = line().querySelector('line');
    const markers = [shaft.getAttribute('marker-start'), shaft.getAttribute('marker-end')];
    assert.ok(markers.every(Boolean) && markers[0] !== markers[1]);
    checkPoint('start', 50, 55);
    checkPoint('end', 40, 25);
    // Keep the grab offset even when the pointer starts off the handle center.
    pointer(handle('end'), 'pointerdown', 41, 26);
    for (const [x, y] of [[50, 30], [75, 30], [75, 55], [75, 80], [50, 80], [25, 80], [25, 55], [25, 30], [50, 30]]) {
        pointer(canvas, 'pointermove', x + 1, y + 1);
        checkPoint('start', 50, 55);
        checkPoint('end', x, y);
        assert.deepEqual([shaft.getAttribute('marker-start'), shaft.getAttribute('marker-end')], markers);
    }
    pointer(canvas, 'pointerup', 76, 56);
    await setImmediate();
    assert.equal(document.activeElement, handle('end'));
    checkPoint('start', 50, 55);
    checkPoint('end', 75, 55);
    byId('undo').click();
    await setImmediate();
    checkPoint('end', 40, 25);
    byId('redo').click();
    await setImmediate();
    checkPoint('end', 75, 55);

    pointer(handle('start'), 'pointerdown', 50, 55);
    pointer(canvas, 'pointermove', 120, -5);
    checkPoint('start', 100, 0);
    checkPoint('end', 75, 55);
    pointer(canvas, 'pointercancel', 120, -5);
    checkPoint('start', 50, 55);
    pointer(handle('start'), 'pointerdown', 50, 55);
    pointer(canvas, 'pointermove', 40, 35);
    pointer(canvas, 'pointerup', 75, 55);
    checkPoint('start', 50, 55);
    assert.deepEqual(requests, [get,
        postEdit('v1', 'lineEndpoint', 0, { shape: 5, lineEndpoint: { end: 'end', x: 75, y: 55 } }),
        restore('v2'), restore('v3'),
    ]);
});

test('Slides recovers the proposed line endpoint after a rejected save', async t => {
    const { byId, document, key, requests } = await openEditor(t, [lineRevision('v1'), conflict]);
    const canvas = byId('canvas');
    canvas.querySelector('.shape-line').focus();
    key(canvas.querySelector('[data-handle="line-end"]'), 'ArrowDown');
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'lineEndpoint', 0, { shape: 5, lineEndpoint: { end: 'end', x: 60, y: 21 } })]);
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Proposed end: x 60 pt, y 21 pt/);
    assert.match(original.value, /x 10 pt, y 20 pt, width 50 pt, height 0 pt/);
});

for (const [label, type, dx, dy, lineFlip] of [
    ['Line', 'line', 0, 150],
    ['Line arrow', 'lineArrow', -200, 0, 'horizontal'],
    ['Double arrow', 'lineDoubleArrow', 0, -150, 'vertical'],
    ['Line', 'line', -200, -150, 'both'],
    ['Line arrow', 'lineArrow', -200, -150, 'both'],
    ['Double arrow', 'lineDoubleArrow', -200, -150, 'both'],
    ['Double arrow', 'lineDoubleArrow', -.5, -150, 'both'],
]) {
    test(`Slides draws ${type} with the pointer direction (${dx}, ${dy})`, async t => {
        const width = Math.abs(dx), height = Math.abs(dy);
        const bounds = { x: 300 + Math.min(dx, 0), y: 200 + Math.min(dy, 0), width, height };
        const editor = await openEditor(t, [drawingRevision('v1'), proof(drawingRevision('v2', bounds))]);
        const pointer = drawingPointer(editor);
        editor.menuAction('insert-shape', 'Draw ' + label.toLowerCase());
        assert.match(editor.byId('draw-hint').textContent, /Click to place or drag from start to end/);
        pointer('pointerdown', 500, 420);
        pointer('pointermove', 500 + dx * 2, 420 + dy * 2);
        const preview = editor.byId('canvas').querySelector('.draw-preview');
        assert.equal(preview.getAttribute('viewBox'), `0 0 ${Math.max(1, width)} ${Math.max(1, height)}`);
        const shaft = preview.querySelector('line');
        assert.deepEqual(['x1', 'y1', 'x2', 'y2'].map(key => Number(shaft.getAttribute(key))),
            [dx < 0 ? width : 0, dy < 0 ? height : 0, dx < 0 ? 0 : width, dy < 0 ? 0 : height]);
        assert.equal(shaft.hasAttribute('marker-start'), type === 'lineDoubleArrow');
        assert.equal(shaft.hasAttribute('marker-end'), type !== 'line');
        pointer('pointerup', 500 + dx * 2, 420 + dy * 2);
        await setImmediate();
        assert.deepEqual(editor.requests, [get, postEdit('v1', 'insertShape', 0, { type, ...bounds, ...(lineFlip && { lineFlip }) })]);
    });
}

test('Slides recovers a rejected reverse line draw with origin and direction', async t => {
    const editor = await openEditor(t, [drawingRevision('v1'), conflict]);
    const pointer = drawingPointer(editor);
    editor.menuAction('insert-shape', 'Draw line arrow');
    pointer('pointerdown', 500, 420);
    pointer('pointerup', 100, 120);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'insertShape', 0, {
        type: 'lineArrow', x: 100, y: 50, width: 200, height: 150, lineFlip: 'both',
    })]);
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local] = editor.byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /type: lineArrow\nOrigin: x 100 pt, y 50 pt\nProposed start: x 300 pt, y 200 pt\nProposed end: x 100 pt, y 50 pt\nlineFlip: both/);
});

test('Slides places a default line arrow when Draw line arrow is clicked on the slide', async t => {
    const bounds = { x: 300, y: 200, width: 144, height: 36 };
    const editor = await openEditor(t, [drawingRevision('v1'), proof(drawingRevision('v2', bounds))]);
    const pointer = drawingPointer(editor);
    editor.menuAction('insert-shape', 'Draw line arrow');
    pointer('pointerdown', 500, 420);
    pointer('pointerup', 499, 419);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'insertShape', 0, { type: 'lineArrow', ...bounds })]);
});

test('Slides places a default text box inside the slide edge, focuses it and undoes the insertion', async t => {
    const bounds = { x: 560, y: 340, width: 240, height: 60 };
    const editor = await openEditor(t, [drawingRevision('v1'), proof(drawingRevision('v2', bounds)), proof(drawingRevision('v3'))]);
    const { byId, document, key, requests } = editor;
    const pointer = drawingPointer(editor);
    const button = byId('insert-shape');
    button.focus();
    key(button, 'ArrowDown');
    assert.equal(button.getAttribute('aria-expanded'), 'true');
    const items = slideMenuItems(document);
    assert.equal(byId('slide-shape-menu').querySelectorAll('svg.slide-shape-preview').length, 10);
    assert.equal(document.activeElement, items.get('Text box'));
    key(document.activeElement, 'ArrowRight');
    assert.equal(document.activeElement, items.get('Draw text box'));
    key(document.activeElement, 'ArrowDown');
    assert.equal(document.activeElement, items.get('Draw rectangle'));
    key(document.activeElement, 'ArrowUp');
    assert.equal(document.activeElement, items.get('Draw text box'));
    key(document.activeElement, 'Enter');
    assert.equal(button.getAttribute('aria-expanded'), 'false');
    assert.equal(document.activeElement, byId('canvas'));
    assert.match(byId('draw-hint').textContent, /Text box.*Click.*drag.*Esc/);
    assert.equal(pointer('pointerdown', 1460, 802), false);
    pointer('pointerup', 1459, 803);
    assert.equal(button.disabled, true);
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'insertShape', 0, { type: 'textBox', ...bounds })]);
    assert.equal(document.activeElement, editor.fields().at(-1));
    assert.equal(document.activeElement.value, '');
    assert.equal(byId('canvas').classList.contains('drawing'), false);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v2'));
});

test('Slides previews a shape in every direction and commits the released bounds at canvas zoom', async t => {
    const bounds = { x: 80, y: 40, width: 320, height: 160 };
    const editor = await openEditor(t, [drawingRevision('v1'), proof(drawingRevision('v2', bounds))]);
    const { byId, document, requests } = editor;
    const canvas = byId('canvas');
    const pointer = drawingPointer(editor);
    editor.menuAction('insert-shape', 'Draw right arrow');
    pointer('pointerdown', 700, 420, 1, editor.fields()[0]);
    const preview = canvas.querySelector('.draw-preview');
    assert.equal(preview.style.width, '18%');
    assert.equal(preview.style.height, '24%');
    for (const [x, y, left, top] of [[1340, 740, 50, 50], [60, 740, 10, 50], [1340, 100, 50, 10], [60, 100, 10, 10]]) {
        pointer('pointermove', x, y);
        assert.deepEqual([preview.style.left, preview.style.top, preview.style.width, preview.style.height],
            [left + '%', top + '%', '40%', '40%']);
        assert.ok(preview.querySelector('polygon'));
    }
    pointer('pointermove', 1700, -50);
    assert.equal(preview.style.width, '50%');
    assert.equal(preview.style.top, '0%');
    pointer('pointerup', 60, 100, 2);
    assert.equal(preview.isConnected, true);
    assert.deepEqual(requests, [get]);
    pointer('pointerup', 60, 100);
    pointer('lostpointercapture', 60, 100);
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'insertShape', 0, { type: 'arrow', color: '#F0AF96', ...bounds })]);
    assert.equal(preview.isConnected, false);
    assert.equal(document.activeElement, canvas.querySelector('.shape[data-selected]'));
});

test('Slides discards drawing on Escape, capture loss, blur or navigation and keeps direct insertion available', async t => {
    const editor = await openEditor(t, [drawingRevision('v1'), drawingRevision('v2', { x: 36, y: 36 })]);
    const { byId, document, requests } = editor;
    const canvas = byId('canvas');
    const pointer = drawingPointer(editor);
    for (const end of ['Escape', 'pointercancel', 'lostpointercapture', 'blur', 'next']) {
        editor.menuAction('insert-shape', 'Draw ellipse');
        pointer('pointerdown', 250, 100);
        pointer('pointermove', 310, 250);
        assert.ok(canvas.querySelector('.draw-preview ellipse'));
        if (end === 'Escape') editor.key(canvas, 'Escape');
        else if (end === 'blur') document.defaultView.dispatchEvent(new document.defaultView.Event('blur'));
        else if (end === 'next') byId('next').click();
        else pointer(end, 310, 250);
        assert.equal(canvas.querySelector('.draw-preview'), null);
        assert.equal(canvas.classList.contains('drawing'), false);
        pointer('pointerup', 310, 250);
    }
    byId('previous').click();
    editor.menuAction('insert-shape', 'Draw text box');
    editor.menuAction('insert-shape', 'Diamond');
    await setImmediate();
    assert.equal(byId('draw-hint').textContent, '');
    assert.deepEqual(requests, [get, postEdit('v1', 'insertShape', 0, { type: 'diamond', color: '#F0AF96' })]);
});

test('Slides cancels a drawing before a peer refresh and blocks placement on a read-only revision', async t => {
    const peer = Promise.withResolvers();
    const editor = await openEditor(t, [identifiedRevision('v1'), () => peer.promise], { collaboration: true });
    const pointer = drawingPointer(editor);
    editor.menuAction('insert-shape', 'Draw rounded rectangle');
    pointer('pointerdown', 120, 100);
    assert.ok(editor.document.querySelector('.draw-preview'));
    await editor.advance(5000, 'v2');
    editor.byId('insert-shape').click();
    const items = slideMenuItems(editor.document);
    assert.equal(isMenuItemDisabled(items.get('Draw rounded rectangle')), true);
    assert.equal(isMenuItemDisabled(items.get('Rounded rectangle')), false);
    editor.key(editor.document.activeElement, 'Escape');
    assert.equal(editor.document.querySelector('.draw-preview'), null);
    pointer('pointerup', 250, 200);
    peer.resolve(Response.json({ ...identifiedRevision('v2'), canEdit: false }));
    await setImmediate();
    assert.equal(editor.byId('save-status').textContent, 'Read-only');
    assert.equal(editor.menuAction('insert-shape', 'Draw text box'), false);
    assert.deepEqual(editor.requests, [get, get]);
});

for (const [direction, middle] of [
    ['horizontally', { ...secondPosition, x: 40 }],
    ['vertically', { ...secondPosition, y: 41 }],
]) test(`Slides distributes unequal objects ${direction} in one undoable move`, async t => {
    const last = { shape: 9, x: 80, y: 70 };
    function three(version, position) {
        const data = multiObjectRevision(version, firstPosition, position);
        data.deck.slides[0].shapes.push({ ...shape([]), id: 9, x: last.x, y: last.y, width: 10, height: 22 });
        return data;
    }
    const editor = await openEditor(t, [three('v1'), proof(three('v2', middle)), proof(three('v3'))]);
    selectTwoObjects(editor);
    editor.byId('align-objects').click();
    const label = 'Distribute ' + direction;
    assert.ok(isMenuItemDisabled(slideMenuItems(editor.document).get(label)));
    editor.key(editor.document.activeElement, 'Escape');
    const canvas = editor.byId('canvas');
    objectClick(canvas.querySelectorAll('.selectable')[2], { shiftKey: true });
    editor.menuAction('align-objects', label);
    await setImmediate();
    assert.equal(canvas.querySelectorAll('[data-selected]').length, 3);
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'moveObjects', 0, {
        positions: [firstPosition, middle, last],
    }), restore('v2')]);
});

test('Slides theme menu saves once and marks the active palette after the deck refreshes', async t => {
    const palette = { id: 'ocean', name: 'Ocean', colors: ['#155C9E', '#178385', '#9E5815', '#245017', '#311544', '#4A159E'] };
    function deck(version, colors) {
        const data = identifiedRevision(version);
        delete data.presenceScope;
        data.deck.themePalettes = [palette];
        for (const slide of data.deck.slides) slide.themeColors = colors;
        return data;
    }
    const editor = await openEditor(t, [deck('v1', []), proof(deck('v2', palette.colors))]);
    editor.menuAction('theme-colors', 'Ocean');
    await setImmediate();
    editor.byId('theme-colors').click();
    const selected = slideMenuItems(editor.document).get('Ocean');
    assert.equal(selected.getAttribute('aria-current'), 'true');
    selected.click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'themeColors', 0, { slideId: 256, type: 'ocean' })]);
});

test('Slides offers chart deletion only when the server can safely remove the associated parts', async t => {
    function deck(version, deletable) {
        const data = chartPointRevision(version);
        data.deck.slides = [data.deck.slides[3]];
        data.deck.slides[0].shapes[1].canDeleteChart = deletable;
        if (!deletable) data.deck.slides[0].shapes[1].chartTransform = { canMove: true };
        return data;
    }
    const after = deck('v2', false);
    after.deck.slides[0].shapes.pop();
    for (const deletable of [false, true]) {
        const editor = await openEditor(t, [deck('v1', deletable), proof(after)]);
        editor.byId('canvas').querySelector('.shape-chart.selectable').click();
        editor.byId('object-actions').click();
        const actions = slideMenuItems(editor.document);
        assert.ok(actions.has('Chart data'));
        assert.equal(actions.has('Delete chart'), deletable);
        if (deletable) actions.get('Delete chart').click();
        else editor.key(editor.document.activeElement, 'Escape');
        await setImmediate();
        assert.deepEqual(editor.requests, deletable ? [get, postEdit('v1', 'deleteObject', 0, { shape: 8 })] : [get]);
    }
});

for (const [direction, coordinates] of [
    ['left', [10, 20, 10, 36]], ['center', [32.5, 20, 27.5, 36]], ['right', [55, 20, 45, 36]],
    ['top', [10, 20, 45, 20]], ['middle', [10, 32, 45, 28]], ['bottom', [10, 44, 45, 36]],
]) test(`Slides aligns objects at the selection's ${direction}`, async t => {
    const [x1, y1, x2, y2] = coordinates;
    const positions = [{ shape: 1, x: x1, y: y1 }, { shape: 8, x: x2, y: y2 }];
    const editor = await openEditor(t, [multiObjectRevision('v1'), proof(multiObjectRevision('v2', ...positions))]);
    selectTwoObjects(editor);
    editor.menuAction('align-objects', `Align ${direction}`);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'moveObjects', 0, { positions })]);
    assert.equal(editor.byId('canvas').querySelectorAll('[data-selected]').length, 2);
    assert.equal(editor.byId('undo').disabled, false);
    editor.menuAction('align-objects', `Align ${direction}`);
    assert.equal(editor.requests.length, 2);
});

test('Slides previews a compound drag and replays acknowledged moves with one request each', async t => {
    const dragged = [{ shape: 1, x: 20, y: 25 }, { shape: 8, x: 55, y: 41 }];
    const acknowledged = [{ ...dragged[0], x: 20.00001 }, dragged[1]];
    const nudged = acknowledged.map(position => ({ ...position, y: position.y + 10 }));
    const editor = await openEditor(t, [multiObjectRevision('v1'), proof(multiObjectRevision('v2', ...acknowledged)),
        proof(multiObjectRevision('v3', ...nudged)), proof(multiObjectRevision('v4', ...acknowledged)),
        proof(multiObjectRevision('v5', ...nudged))]);
    const { byId, key } = editor;
    const canvas = byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const [first, second] = selectTwoObjects(editor);
    const { PointerEvent } = canvas.ownerDocument.defaultView;
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, altKey: true, bubbles: true, cancelable: true,
    }));
    pointer(first.querySelector('textarea'), 'pointerdown', 20, 40);
    pointer(canvas, 'pointermove', 40, 50);
    assert.equal(first.style.left, '20%');
    assert.equal(Math.round(parseFloat(second.style.left)), 55);
    assert.deepEqual(editor.requests, [get]);
    pointer(canvas, 'pointerup', 40, 50);
    await setImmediate();
    const handle = canvas.querySelector('.object-handle');
    key(handle, 'ArrowDown', { shiftKey: true });
    await setImmediate();
    byId('undo').click();
    await setImmediate();
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [
        get, postEdit('v1', 'moveObjects', 0, { positions: dragged }), chained(postEdit('v2', 'moveObjects', 0, { positions: nudged })),
        restore('v3'), restore('v4'),
    ]);
    assert.equal(canvas.querySelectorAll('[data-selected]').length, 2);
    assert.equal(byId('redo').disabled, true);
});

test('Slides keeps every original and requested position after rejecting a compound move', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [multiObjectRevision('v1'), () => pending.promise]);
    const [first, second] = selectTwoObjects(editor);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 400, height: 400 });
    const { PointerEvent } = editor.document.defaultView;
    const pointer = (target, type, clientX) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY: 20, pointerId: 1, button: 0, altKey: true, bubbles: true, cancelable: true,
    }));
    pointer(second, 'pointerdown', 20);
    pointer(canvas, 'pointerup', 24);
    await setImmediate();
    assert.equal(first.style.left, '11%');
    assert.equal(second.style.left, '46%');
    pending.resolve(conflict());
    await setImmediate();
    assert.equal(first.style.left, '10%');
    assert.equal(second.style.left, '45%');
    assert.equal(editor.byId('align-objects').disabled, true);
    assert.equal(editor.byId('undo').disabled, true);
    editor.key(second, 'ArrowRight');
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'moveObjects', 0, {
        positions: [{ shape: 1, x: 11, y: 20 }, { shape: 8, x: 46, y: 36 }],
    })]);
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local, original] = editor.byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Object 1 \(ID 1\)\nx 11 pt, y 20 pt\nObject 2 \(ID 8\)\nx 46 pt, y 36 pt/);
    assert.match(original.value, /Object 1 \(ID 1\)\nx 10 pt, y 20 pt\nObject 2 \(ID 8\)\nx 45 pt, y 36 pt/);
});

test('Slides saves pending text before a compound move and blocks other commands until it finishes', async t => {
    const saved = multiObjectRevision('v2');
    const positions = [{ shape: 1, x: 11, y: 20 }, { shape: 8, x: 46, y: 36 }];
    const moved = multiObjectRevision('v3', ...positions);
    const undone = multiObjectRevision('v4');
    for (const data of [saved, moved, undone]) data.deck.slides[0].shapes[0].paragraphs[0].text = 'Local title';
    const { promise, resolve } = Promise.withResolvers();
    const editor = await openEditor(t, [multiObjectRevision('v1'), saved, () => promise, proof(undone)]);
    editor.edit(0, 'Local title');
    const [, second] = selectTwoObjects(editor);
    editor.key(second, 'ArrowRight');
    await setImmediate();
    assert.equal(editor.byId('align-objects').disabled, true);
    assert.equal(editor.menuAction('align-objects', 'Align left'), false);
    editor.key(second, 'ArrowUp');
    resolve(Response.json(proof(moved)));
    await setImmediate();
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'moveObjects', 0, { positions }),
        restore('v3')]);
    assert.deepEqual(editor.values(), ['Local title']);
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
});

test('Slides reports a compound acknowledgement with an unexpected position', async t => {
    const wrong = multiObjectRevision('v2', { ...firstPosition, x: 11 });
    const editor = await openEditor(t, [multiObjectRevision('v1'), wrong]);
    const [, second] = selectTwoObjects(editor);
    editor.key(second, 'ArrowRight');
    await setImmediate();
    assert.match(editor.byId('message').textContent, /did not match the requested object positions/);
    assert.equal(editor.byId('align-objects').disabled, true);
    assert.equal(editor.byId('undo').disabled, true);
});

for (const [mismatch, changeTarget] of [
    ['positions', shape => { shape.x = 45.1; }],
    ['identities', shape => { shape.id = 4; }],
]) test(`Slides stops compound replay when the saved ${mismatch} do not match`, async t => {
    const positions = [{ shape: 1, x: 11, y: 20 }, { shape: 8, x: 46, y: 36 }];
    const wrong = multiObjectRevision('v3');
    changeTarget(wrong.deck.slides[0].shapes[1]);
    const editor = await openEditor(t, [multiObjectRevision('v1'), proof(multiObjectRevision('v2', ...positions)), wrong]);
    const [, second] = selectTwoObjects(editor);
    editor.key(second, 'ArrowRight');
    await setImmediate();
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'moveObjects', 0, { positions }),
        restore('v2')]);
    assert.match(editor.byId('message').textContent, /saved result did not match/);
    assert.equal(editor.byId('redo').disabled, true);
    assert.equal(editor.byId('align-objects').disabled, true);
});

test('Slides moves and resizes a nested object in the displayed coordinate system', async t => {
    const data = groupedRevision('v1');
    const grouped = data.deck.slides[0].shapes[0];
    Object.assign(grouped, { x: 70, y: 10, groupTransform: { canMove: true, canResize: true } });
    const moved = groupedRevision('v2');
    Object.assign(moved.deck.slides[0].shapes[0], grouped, { x: 80, y: 20 });
    const resized = groupedRevision('v3');
    Object.assign(resized.deck.slides[0].shapes[0], grouped, { x: 80, y: 30, width: 45 });
    const restored = { ...moved, version: 'v4', csrfToken: 'token-v4' };
    const resizedAgain = { ...resized, version: 'v5', csrfToken: 'token-v5' };
    for (const revision of [data, moved, resized]) revision.deck.slides[0].slideId = 256;
    const editor = await openEditor(t, [data, proof(moved), proof(resized), proof(restored), proof(resizedAgain)]);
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
    assert.equal(editor.byId('object-actions').disabled, false);
    editor.byId('object-actions').click();
    assertGroupedArrangeMenu(editor.document);
    editor.key(editor.document.activeElement, 'Escape');
    pointer(canvas, 'pointerup', 100, 90);
    await setImmediate();
    pointer(canvas.querySelector('[data-handle="w"]'), 'pointerdown', 80, 70);
    pointer(canvas, 'pointerup', 80, 90);
    await setImmediate();

    assert.deepEqual(editor.requests, [get, postEdit('v1', 'transform', 0, { shape: 12, x: 80, y: 20 }),
        chained(postEdit('v2', 'transform', 0, { shape: 12, width: 45, y: 30 }))]);
    assert.equal(editor.document.activeElement.dataset.handle, 'w');
    editor.key(editor.document.activeElement, 'Delete');
    assert.equal(editor.requests.length, 3);

    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v3'));
    editor.byId('redo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v4'));
});

test('Slides keeps keyboard object controls available while editing a text area', async t => {
    const editor = await openEditor(t, [revision('v1')]);
    const canvas = editor.byId('canvas');
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(2, 4);
    canvas.click();
    assert.equal(canvas.querySelector('.object-frame'), null);
    assert.equal(editor.document.activeElement, field);

    field.click();
    const frame = canvas.querySelector('.object-frame');
    assert.ok(frame.querySelector('[aria-label="Move selected object"]'));
    assert.equal(frame.dataset.moveEdge, 's');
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

    field.click();
    editor.key(field, 'Escape');
    assert.equal(editor.document.activeElement, canvas);
    assert.ok(canvas.querySelector('.object-frame'));
    const resize = canvas.querySelector('[aria-label="Resize bottom right"]');
    resize.focus();
    assert.equal(editor.document.activeElement, resize);
    editor.key(resize, 'Escape');
    assert.equal(canvas.querySelector('.object-frame'), null);
});

test('Slides inserts after the current slide, moves to the final index and preserves the slide on a delete conflict', async t => {
    const inserted = [259, 'Inserted slide'];
    const editor = await openEditor(t, [identifiedRevision('v1'),
        identifiedRevision('v2', [firstSlide, inserted, secondSlide, thirdSlide]),
        identifiedRevision('v3', [firstSlide, secondSlide, inserted, thirdSlide]), conflict],
    { collaboration: true, observeThumbnails: true });
    const rail = editor.byId('thumbnails');
    const [first, second, third] = rail.children;
    editor.thumbnailObserver.show(second, true);
    const firstPreview = first.querySelector('.shape');
    const secondPreview = second.querySelector('.shape');

    editor.byId('new-slide').click();
    await setImmediate();
    const added = rail.children[1];
    assert.deepEqual([...rail.children], [first, added, second, third]);
    assert.deepEqual(editor.thumbnailObserver.targets, new Set(rail.children));
    assert.equal(first.querySelector('.shape'), firstPreview);
    assert.equal(second.querySelector('.shape'), secondPreview);
    assert.equal(editor.thumbnail(1), inserted[1]);
    assert.equal(third.querySelector('.shape'), null);
    [...rail.children].forEach((button, i) => assertThumbnailLabel(button, i + 1));
    assert.deepEqual(editor.values(), ['Inserted slide']);
    assert.equal(editor.document.activeElement, editor.fields()[0]);
    editor.menuAction('slide-actions', 'Move slide later');
    await setImmediate();
    assert.deepEqual([...rail.children], [first, second, added, third]);
    assert.equal(editor.byId('position').value, 'Slide 3 of 4');
    editor.menuAction('slide-actions', 'Delete slide');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 0), postEdit('v2', 'slideMove', 1, { target: 2 }),
        postEdit('v3', 'slideDelete', 2)]);
    assert.deepEqual(editor.values(), ['Inserted slide']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.equal(editor.byId('slide-actions').disabled, true);
    assert.equal(editor.menuAction('slide-actions', 'Delete slide'), false);
});

const slideLayouts = [
    ['title', 'Title slide', ['Title', 'Subtitle']],
    ['titleContent', 'Title and content', ['Title', 'Content']],
    ['section', 'Section header', ['Title', 'Subtitle']],
    ['twoContent', 'Two content', ['Title', 'Content', 'Content']],
    ['comparison', 'Comparison', ['Title', 'Heading', 'Content', 'Heading', 'Content']],
    ['titleOnly', 'Title only', ['Title']],
    ['blank', 'Blank', []],
    ['contentCaption', 'Content with caption', ['Title', 'Caption', 'Content']],
];

const thumbnailActions = ['New slide', 'Duplicate slide', 'Delete slide', 'Move slide earlier', 'Move slide later'];

const isMenuItemDisabled = item => item.disabled || item.getAttribute('aria-disabled') === 'true';

function openSlideMenu(document) {
    return [...document.querySelectorAll('[role="menu"]')].find(menu => !menu.closest('[hidden], [aria-hidden="true"]'));
}

function slideMenuItems(document) {
    const menu = openSlideMenu(document);
    assert.ok(menu, 'Expected an open slide menu');
    return new Map([...menu.querySelectorAll('[role="menuitem"]')].map(item => [
        item.getAttribute('aria-label') ?? item.textContent.trim(), item,
    ]));
}

function assertGroupedArrangeMenu(document, context = false) {
    const items = slideMenuItems(document);
    assert.deepEqual([...items.keys()], [
        ...(context ? ['Edit text'] : []), 'Size and position',
        'Bring forward', 'Send backward', 'Bring to front', 'Send to back', 'Delete object',
    ]);
    assert.equal(isMenuItemDisabled(items.get('Size and position')), false);
    for (const [label, item] of items) {
        if (label === 'Edit text') continue;
        assert.ok(item.querySelector('.editor-menu-icon svg'), label);
        if (label === 'Size and position') continue;
        assert.equal(isMenuItemDisabled(item), true, label);
        assert.match(item.title, /group/i);
    }
}

function rightClick(target) {
    const { MouseEvent } = target.ownerDocument.defaultView;
    return target.dispatchEvent(new MouseEvent('contextmenu', {
        bubbles: true, cancelable: true, button: 2, clientX: 120, clientY: 100,
    }));
}

test('Slides can insert and undo the first slide in an empty presentation', async t => {
    const empty = version => identifiedRevision(version, []);
    const editor = await openEditor(t, [empty('v1'), withAppendedSlide(empty('v2')), proof(empty('v3')), withAppendedSlide(empty('v4'))],
        { collaboration: true });
    const { byId, document, requests } = editor;
    byId('new-slide').click();
    await setImmediate();
    assert.equal(byId('position').value, 'Slide 1 of 1');
    assert.equal(document.activeElement, editor.fields()[0]);
    byId('undo').click();
    await setImmediate();
    assert.equal(byId('position').value, 'No slides');
    byId('redo').click();
    await setImmediate();
    assert.equal(byId('position').value, 'Slide 1 of 1');
    assert.deepEqual(requests, [get, postEdit('v1', 'slideInsert', 0), restore('v2'), restore('v3')]);
});

for (const command of ['New slide', 'Ctrl+M', 'Add slide at end']) {
    test(`Slides keeps Undo and Redo for ${command} after autosaving the new title`, async t => {
        const original = version => identifiedRevision(version);
        const inserted = version => withAppendedSlide(original(version));
        const title = 'Added title';
        const edited = withAppendedSlide(original('v3'), [placeholderShape(-1, 4, title), placeholderShape(-2)]);
        const cleared = version => withAppendedSlide(original(version), [placeholderShape(-1, 4), placeholderShape(-2)]);
        const editor = await openEditor(t, [original('v1'), inserted('v2'), edited, cleared('v4'), proof(original('v5')),
            cleared('v6')], { collaboration: true });
        const { byId, document, requests } = editor;
        const append = command === 'Add slide at end';
        byId('next').click();
        if (append) editor.menuAction('slide-actions', command);
        else {
            byId('next').click();
            if (command === 'New slide') byId('new-slide').click();
            else assert.equal(editor.key(editor.fields()[0], 'm', { ctrlKey: true }), false);
        }
        await setImmediate();
        assert.equal(openSlideMenu(document), undefined);
        assert.equal(byId('position').value, 'Slide 4 of 4');
        assert.deepEqual(editor.values(), ['', '']);
        assert.equal(document.activeElement, editor.fields()[0]);
        assert.equal(byId('undo').disabled, false);
        editor.edit(0, title);
        await editor.advance(1500);
        assert.equal(byId('save-status').textContent, 'Autosaved');
        byId('undo').click();
        assert.equal(editor.values()[0], '');
        byId('undo').click();
        await setImmediate();
        assert.equal(byId('position').value, append ? 'Slide 2 of 3' : 'Slide 3 of 3');
        byId('redo').click();
        await setImmediate();
        assert.equal(byId('position').value, 'Slide 4 of 4');
        byId('redo').click();
        assert.equal(editor.values()[0], title);
        assert.deepEqual(requests, [get, postEdit('v1', 'slideInsert', 2),
            chained(post('v2', { slide: 3, shape: -1, paragraph: 0, text: title })),
            chained(post('v3', { slide: 3, shape: 4, paragraph: 0, text: '' })),
            restore('v4', 'v2'), restore('v5')]);
    });
}

test('Slides appends after an in-flight save and keeps earlier text Undo', async t => {
    const pending = Promise.withResolvers();
    const saved = version => identifiedRevision(version, [firstSlide, [257, 'Edited']]);
    const editor = await openEditor(t, [identifiedRevision('v1', [firstSlide, secondSlide]), () => pending.promise,
        withAppendedSlide(saved('v3')), proof(saved('v4'))], { collaboration: true });
    const { byId, requests } = editor;
    byId('next').click();
    editor.edit(0, 'Edited');
    await editor.advance(1500);
    byId('new-slide').click();
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', { slide: 1, shape: 1, paragraph: 0, text: 'Edited' })]);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    pending.resolve(Response.json(proof(saved('v2'))));
    await setImmediate();
    assert.deepEqual(requests.at(-1), chained(postEdit('v2', 'slideInsert', 1)));
    assert.equal(byId('position').value, 'Slide 3 of 3');
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v3'));
    byId('undo').click();
    assert.deepEqual(editor.values(), [secondSlide[1]]);
});

test('Slides changes the chosen slide in place and preserves its content through Undo and Redo', async t => {
    const revision = (version, changed = false) => {
        const data = identifiedRevision(version, [firstSlide, secondSlide]);
        const target = data.deck.slides[1];
        target.canChangeLayout = true;
        if (changed) target.shapes.push({ ...shape(['']), id: 2, placeholder: 'Content' });
        return data;
    };
    const editor = await openEditor(t, [revision('v1'), proof(revision('v2', true)), proof(revision('v3')),
        proof(revision('v4', true))], { collaboration: true });
    const { byId, document, requests } = editor;
    const button = byId('change-slide-layout');
    assert.equal(button.disabled, true);
    rightClick(byId('thumbnails').children[1]);
    assert.equal(button.disabled, false);
    slideMenuItems(document).get('Change slide layout').click();
    assert.equal(byId('slide-layout-gallery').getAttribute('aria-label'), 'Change slide layout');
    slideMenuItems(document).get('Title and content').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), postEdit('v1', 'slideLayout', 1, { type: 'titleContent' }));
    assert.deepEqual(editor.values(), [secondSlide[1], '']);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v2'));
    assert.deepEqual(editor.values(), [secondSlide[1]]);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v3'));
    assert.deepEqual(editor.values(), [secondSlide[1], '']);
    button.focus();
    editor.key(button, 'ArrowDown');
    assert.equal(button.getAttribute('aria-expanded'), 'true');
    editor.key(document.activeElement, 'Escape');
    assert.equal(button.getAttribute('aria-expanded'), 'false');
    assert.equal(document.activeElement, button);
});

for (const [type, name, labels] of slideLayouts) {
    test(`Slides inserts the explicit ${name} layout at the end`, async t => {
        const inserted = identifiedRevision('v2', [firstSlide, secondSlide]);
        const layout = inserted.deck.slides[1];
        layout.shapes = labels.map((placeholder, index) => ({
            ...shape(['']), id: index + 2, placeholder,
            x: labels.indexOf(placeholder) === index ? 5 : 50, y: index * 15, width: 40, height: 12,
        }));
        const revisions = [identifiedRevision('v1', [firstSlide]), inserted];
        if (type === 'comparison') {
            const edited = structuredClone(inserted);
            edited.version = 'v3';
            edited.csrfToken = 'token-v3';
            edited.deck.slides[1].shapes[2].paragraphs[0].text = 'Actual revenue';
            edited.deck.slides[1].shapes[4].paragraphs[0].text = 'Budgeted revenue';
            revisions.push(edited);
        }
        const editor = await openEditor(t, revisions, { collaboration: true });
        const button = editor.byId('new-slide-layout');
        button.focus();
        button.click();
        slideMenuItems(editor.document).get(name).click();
        await setImmediate();
        assert.equal(openSlideMenu(editor.document), undefined);
        assert.equal(editor.byId('position').value, 'Slide 2 of 2');
        const requests = [get, postEdit('v1', 'slideInsert', 0, { type })];
        assert.deepEqual(editor.requests, requests);
        assert.deepEqual(editor.values(), labels.map(() => ''));
        const fields = editor.fields();
        const fieldLabels = labels.map((label, index) => labels.indexOf(label) === labels.lastIndexOf(label) ? label :
            `${labels.indexOf(label) === index ? 'Left' : 'Right'} ${label.toLowerCase()}`);
        assert.deepEqual(fields.map(field => field.getAttribute('aria-label')), fieldLabels);
        assert.ok(fields.every(field => field.placeholder));
        assert.equal(editor.document.activeElement, fields[0] ?? editor.byId('canvas'));
        if (type === 'comparison') {
            editor.edit(2, 'Actual revenue');
            editor.edit(4, 'Budgeted revenue');
            editor.save();
            await setImmediate();
            assert.deepEqual(editor.requests, [...requests, post('v2',
                { slide: 1, shape: 4, paragraph: 0, text: 'Actual revenue' },
                { slide: 1, shape: 6, paragraph: 0, text: 'Budgeted revenue' })]);
            assert.deepEqual(editor.values(), ['', '', 'Actual revenue', '', 'Budgeted revenue']);
        }
    });
}

test('Slides aligns the gallery with New slide and returns focus to its arrow on Escape', async t => {
    const editor = await openEditor(t, [identifiedRevision('v1')], { collaboration: true });
    const button = editor.byId('new-slide-layout');
    button.parentElement.getBoundingClientRect = () => ({ left: 24, top: 56, bottom: 88 });
    button.getBoundingClientRect = () => ({ left: 120, top: 56, bottom: 88 });
    button.focus();
    for (const guard of ['altKey', 'ctrlKey', 'metaKey', 'shiftKey', 'isComposing', 'repeat']) {
        assert.equal(editor.key(button, 'ArrowDown', { [guard]: true }), true, guard);
        assert.equal(openSlideMenu(editor.document), undefined, guard);
    }
    button.addEventListener('keydown', event => event.preventDefault(), { once: true, capture: true });
    assert.equal(editor.key(button, 'ArrowDown'), false);
    assert.equal(openSlideMenu(editor.document), undefined);
    assert.equal(editor.key(button, 'ArrowDown'), false);
    const focused = editor.document.activeElement;
    const items = slideMenuItems(editor.document);
    assert.deepEqual([...items.keys()].sort(), slideLayouts.map(([, label]) => label).sort());
    assert.equal(focused, items.get('Title slide'));
    assert.equal(openSlideMenu(editor.document).style.left, '24px');
    editor.key(focused, 'Escape');
    assert.equal(openSlideMenu(editor.document), undefined);
    assert.equal(editor.document.activeElement, button);
    assert.deepEqual(editor.requests, [get]);
});

test('Slides duplicates the selected slide from the toolbar', async t => {
    const copy = [259, secondSlide[1]];
    const snapshot = (version, duplicate) => {
        const data = identifiedRevision(version, [firstSlide, secondSlide, ...(duplicate ? [copy] : []), thirdSlide]);
        data.deck.slides.at(-1).sectionName = duplicate ? 'Summary' : 'Review';
        return data;
    };
    const editor = await openEditor(t, [snapshot('v1'), proof(snapshot('v2', true)), proof(snapshot('v3')), proof(snapshot('v4', true))],
    { collaboration: true, observeThumbnails: true });
    const rail = editor.byId('thumbnails');
    const [first, second, third] = rail.children;
    const button = editor.byId('duplicate-slide');
    assert.equal(button.getAttribute('aria-label'), 'Duplicate slide');
    assert.equal(button.title, 'Duplicate this slide.');

    editor.thumbnailObserver.show(first, true);
    second.click();
    const firstPreview = first.querySelector('.shape');
    const sourcePreview = second.querySelector('.shape');
    button.click();
    assert.equal(button.disabled, true);
    button.click();
    await setImmediate();
    assert.equal(button.disabled, false);
    assert.equal(openSlideMenu(editor.document), undefined);
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideDuplicate', 1)]);
    assert.equal(editor.byId('position').value, 'Slide 3 of 4');
    const duplicate = rail.children[2];
    assert.deepEqual([...rail.children], [first, second, duplicate, third]);
    assert.deepEqual(editor.thumbnailObserver.targets, new Set(rail.children));
    assert.equal(first.querySelector('.shape'), firstPreview);
    assert.equal(second.querySelector('.shape'), sourcePreview);
    assert.equal(editor.thumbnail(2), secondSlide[1]);
    assert.equal(third.querySelector('.shape'), null);
    third.click();
    assert.deepEqual(editor.values(), [thirdSlide[1]]);
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual([...rail.children], [first, second, third]);
    assertThumbnailLabel(third, 3, 'Review');
    second.click();
    third.click();
    assert.deepEqual(editor.values(), [thirdSlide[1]]);
    assert.equal(editor.byId('position').value, 'Slide 3 of 3');
    editor.byId('redo').click();
    await setImmediate();
    assert.equal(rail.children[3], third);
    assertThumbnailLabel(third, 4, 'Summary');
    first.click();
    third.click();
    assert.deepEqual(editor.values(), [thirdSlide[1]]);
    assert.equal(editor.byId('position').value, 'Slide 4 of 4');
});

test('Slides right-click selects the thumbnail and saves dirty text before duplicating its slide', async t => {
    const localFirst = [firstSlide[0], 'Draft on the first slide'];
    const copy = [259, secondSlide[1]];
    const editor = await openEditor(t, [identifiedRevision('v1'),
        identifiedRevision('v2', [localFirst, secondSlide, thirdSlide]),
        identifiedRevision('v3', [localFirst, secondSlide, copy, thirdSlide])], { collaboration: true });
    const rail = editor.byId('thumbnails');
    const target = rail.children[1];
    editor.edit(0, localFirst[1]);
    assert.equal(rightClick(target.querySelector('.slide')), false);
    assert.equal(rail.querySelector('[aria-current]'), target);
    assert.deepEqual(editor.values(), [secondSlide[1]]);
    const items = slideMenuItems(editor.document);
    assert.deepEqual([...items.keys()], ['New slide', 'New slide with layout', 'Change slide layout', 'Duplicate slide',
        'Move slide earlier', 'Move slide later', 'Delete slide', 'Paste object', 'Slide background…', 'Present from here']);
    const menuItems = editor.byId('slide-context-menu').querySelectorAll('[role="menuitem"]');
    assert.equal(menuItems.length, items.size);
    for (const item of menuItems) {
        assert.ok(item.querySelector('.editor-menu-icon[aria-hidden="true"] > svg[viewBox="0 0 24 24"]'));
    }
    assert.ok(items.get('Delete slide').classList.contains('editor-menu-destructive'));
    assert.deepEqual(editor.requests, [get]);
    items.get('Duplicate slide').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, localFirst[1])), postEdit('v2', 'slideDuplicate', 1)]);
    assert.equal(editor.byId('position').value, 'Slide 3 of 4');
    assert.equal(editor.document.activeElement, rail.children[2]);
    rail.firstElementChild.click();
    assert.deepEqual(editor.values(), [localFirst[1]]);
});

test('Slides opens the focused thumbnail menu by keyboard and restores focus on Escape', async t => {
    const editor = await openEditor(t, [identifiedRevision('v1')], { collaboration: true });
    const target = editor.byId('thumbnails').lastElementChild;
    for (const [key, modifiers] of [['F10', { shiftKey: true }], ['ContextMenu', {}]]) {
        target.focus();
        assert.equal(editor.key(target, key, modifiers), false);
        assert.equal(target.getAttribute('aria-current'), 'true');
        const focused = editor.document.activeElement;
        assert.ok(openSlideMenu(editor.document)?.contains(focused));
        editor.key(focused, 'Escape');
        assert.equal(openSlideMenu(editor.document), undefined);
        assert.equal(editor.document.activeElement, target);
    }
    assert.deepEqual(editor.requests, [get]);
});

for (const modifier of ['ctrlKey', 'metaKey']) {
    test(`Slides duplicates a focused thumbnail with ${modifier === 'ctrlKey' ? 'Ctrl' : 'Cmd'}+D`, async t => {
        const copy = [259, thirdSlide[1]];
        const editor = await openEditor(t, [identifiedRevision('v1'),
            identifiedRevision('v2', [firstSlide, secondSlide, thirdSlide, copy])], { collaboration: true });
        const target = editor.byId('thumbnails').lastElementChild;
        target.focus();
        assert.equal(editor.key(target, 'd', { [modifier]: true }), false);
        await setImmediate();
        assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideDuplicate', 2)]);
        assert.equal(editor.byId('position').value, 'Slide 4 of 4');
        assert.equal(editor.document.activeElement, editor.byId('thumbnails').lastElementChild);
    });
}

for (const [name, slides, index, enabled, disabled] of [
    ['at the first slide', [firstSlide, secondSlide], 0, 'Move slide later', ['Move slide earlier']],
    ['at the last slide', [firstSlide, secondSlide], 1, 'Move slide earlier', ['Move slide later']],
    ['with one slide', [firstSlide], 0, 'Duplicate slide', ['Delete slide', 'Move slide earlier', 'Move slide later']],
    ['at the slide limit', Array.from({ length: 256 }, (_, index) => [256 + index, String(index)]),
        1, 'Delete slide', ['New slide', 'Duplicate slide']],
]) {
    test(`Slides guards thumbnail commands ${name}`, async t => {
        const editor = await openEditor(t, [identifiedRevision('v1', slides)], {
            collaboration: true,
            confirm: () => assert.fail('Unexpected deletion prompt'),
        });
        const target = editor.byId('thumbnails').children[index];
        rightClick(target);
        const items = slideMenuItems(editor.document);
        assert.equal(isMenuItemDisabled(items.get(enabled)), false);
        const duplicate = editor.byId('duplicate-slide');
        assert.equal(duplicate.disabled, disabled.includes('Duplicate slide'));
        for (const label of disabled) {
            const item = items.get(label);
            assert.equal(isMenuItemDisabled(item), true, label);
            item.click();
        }
        if (disabled.includes('Duplicate slide')) {
            duplicate.click();
            editor.key(editor.document.activeElement, 'Escape');
            editor.key(target, 'd', { ctrlKey: true });
        }
        await setImmediate();
        assert.deepEqual(editor.requests, [get]);
    });
}

for (const lock of ['canEdit', 'readOnly', 'slideManagementReadOnly']) {
    test(`Slides blocks thumbnail and layout commands when ${lock} disables slide authoring`, async t => {
        const initial = identifiedRevision('v1');
        if (lock === 'canEdit') initial.canEdit = false;
        else initial.deck[lock] = true;
        const editor = await openEditor(t, [initial], {
            collaboration: true,
            status: lock === 'slideManagementReadOnly' ? 'Saved' : 'Read-only',
            confirm: () => assert.fail('Unexpected deletion prompt'),
        });
        assert.equal(editor.byId('new-slide').disabled, true);
        const duplicate = editor.byId('duplicate-slide');
        assert.equal(duplicate.disabled, true);
        duplicate.click();
        const gallery = editor.byId('new-slide-layout');
        assert.equal(gallery.disabled, true);
        gallery.click();
        assert.equal(openSlideMenu(editor.document), undefined);

        const target = editor.byId('thumbnails').children[1];
        target.focus();
        rightClick(target);
        editor.key(target, 'F10', { shiftKey: true });
        editor.key(target, 'ContextMenu');
        if (openSlideMenu(editor.document)) {
            const items = slideMenuItems(editor.document);
            for (const label of [...thumbnailActions, 'New slide with layout', 'Change slide layout']) {
                const item = items.get(label);
                if (!item) continue;
                assert.equal(isMenuItemDisabled(item), true, label);
                item.click();
            }
            editor.key(editor.document.activeElement, 'Escape');
        }
        target.focus();
        editor.key(target, 'd', { ctrlKey: true });
        await setImmediate();
        assert.deepEqual(editor.requests, [get]);
    });
}

function objectClipboard() {
    const entries = new Map();
    return {
        entries,
        dispatch(target, type, transfer) {
            const event = new target.ownerDocument.defaultView.Event(type, { bubbles: true, cancelable: true });
            event.clipboardData = {
                ...transfer,
                setData: (key, value) => entries.set(key, value),
                getData: key => entries.get(key) ?? '',
            };
            return target.dispatchEvent(event);
        },
    };
}

const picture = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jPscAAAAASUVORK5CYII=';

function pictureFile(window) {
    return new window.File([Buffer.from(picture, 'base64')], 'picture.png', { type: 'image/png' });
}

function pictureRevision(version, drawing = {}, data = 'AA==') {
    const revision = identifiedRevision(version);
    delete revision.presenceScope;
    revision.deck.images = ['data:image/png;base64,' + data];
    revision.deck.slides[0].shapes.push({
        ...shape([]), id: 2, x: 40, y: 30,
        drawing: { image: 0, rotation: 0, canEditPicture: true, altText: 'Sunrise', ...drawing },
    });
    return revision;
}

test('Slides picture tools replace immediately from selection, preserve selection and undo', async t => {
    const editor = await openEditor(t, [pictureRevision('v1'), proof(pictureRevision('v2', {}, picture)), proof(pictureRevision('v3'))]);
    const { document, byId, requests, key } = editor;
    const canvas = byId('canvas');
    const box = canvas.querySelector('img').closest('.shape');
    assert.equal(byId('picture-tools').hidden, true);
    box.click();
    assert.equal(byId('picture-tools').hidden, false);
    key(box, 'Enter');
    assert.equal(document.activeElement, byId('replace-image'));
    const commands = slideCommands(document);
    for (const id of ['replace-image', 'picture-crop', 'picture-alt']) assert.ok(commands.command(id));
    const input = byId('image-file');
    let opens = 0;
    input.addEventListener('click', () => opens++);
    byId('replace-image').click();
    assert.equal(opens, 1);
    Object.defineProperty(input, 'files', { value: [pictureFile(document.defaultView)] });
    input.dispatchEvent(new document.defaultView.Event('change'));
    for (let i = 0; i < 8 && requests.length < 2; i++) await setImmediate();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'replaceImage', 0, { shape: 2, data: picture })]);
    assert.equal(canvas.querySelector('[data-selected] img').src, 'data:image/png;base64,' + picture);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v2'));
    assert.equal(canvas.querySelector('[data-selected] img').alt, 'Sunrise');
    assert.equal(canvas.querySelector('[data-selected] img').src, 'data:image/png;base64,AA==');
});

test('Slides picture crop previews pointer and keyboard edits, keeps signed margins and resets', async t => {
    const initial = { left: .1, top: -.1, right: .15, bottom: 0 };
    const crop = { ...initial, left: .3, right: .16 };
    const editor = await openEditor(t, [pictureRevision('v1', { crop: initial }),
        proof(pictureRevision('v2', { crop })), proof(pictureRevision('v3'))]);
    const { document, byId, key, requests } = editor;
    const canvas = byId('canvas');
    const pointer = drawingPointer(editor);
    const box = canvas.querySelector('img').closest('.shape');
    assert.equal(rightClick(box), false);
    const menu = slideMenuItems(document);
    for (const label of ['Replace picture', 'Crop picture', 'Picture alt text']) assert.ok(menu.has(label));
    menu.get('Crop picture').click();
    const layer = canvas.querySelector('.picture-crop');
    const left = layer.querySelector('[data-crop="left"]');
    const right = layer.querySelector('[data-crop="right"]');
    assert.equal(document.activeElement, left);
    pointer('pointerdown', 100, 50, 1, left);
    pointer('pointermove', 260, 50, 1, layer);
    assert.equal(layer.querySelector('.picture-crop-window').style.left, '30%');
    assert.equal(byId('save-status').textContent, 'Draft');
    pointer('pointercancel', 260, 50, 1, layer);
    assert.equal(byId('save-status').textContent, 'Saved');
    pointer('pointerdown', 100, 50, 1, left);
    pointer('pointerup', 260, 50, 1, layer);
    key(right, 'ArrowLeft');
    assert.match(right.getAttribute('aria-label'), /16%/);
    assert.equal(requests.length, 1);
    assert.ok(parseFloat(byId('picture-preview').querySelector('img').style.width) > 180);
    key(right, 'Enter');
    await setImmediate();
    assert.deepEqual(requests.at(-1), postEdit('v1', 'pictureCrop', 0, { shape: 2, crop }));
    assert.equal(canvas.querySelector('.picture-crop'), null);
    assert.equal(byId('save-status').textContent, 'Saved');
    byId('picture-crop').click();
    byId('picture-reset').click();
    byId('save').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), chained(postEdit('v2', 'pictureCrop', 0, {
        shape: 2, crop: { left: 0, top: 0, right: 0, bottom: 0 },
    })));
    assert.ok(canvas.querySelector('[data-selected] img'));
});

test('Slides picture alt text is searchable, cancellable, bounded and clearable', async t => {
    const editor = await openEditor(t, [pictureRevision('v1'), proof(pictureRevision('v2', { altText: null }))]);
    const { document, byId, input, key, requests } = editor;
    const canvas = byId('canvas');
    const box = canvas.querySelector('img').closest('.shape');
    assert.equal(box.querySelector('img').alt, 'Sunrise');
    byId('find').click();
    input('find-text', 'sunrise');
    assert.ok(box.hasAttribute('data-find-match'));
    byId('find-close').click();
    box.click();
    slideCommands(document).command('picture-alt').run();
    const field = byId('picture-alt-text');
    assert.equal(document.activeElement, field);
    assert.equal(field.value, 'Sunrise');
    input(field.id, 'x'.repeat(1001));
    assert.equal(byId('picture-apply').disabled, true);
    key(field, 'Escape');
    assert.equal(requests.length, 1);
    assert.equal(document.activeElement, box);
    byId('picture-alt').click();
    input(field.id, '');
    key(field, 's', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'pictureAlt', 0, { shape: 2, text: '' })]);
    assert.equal(canvas.querySelector('[data-selected] img').alt, '');
});

test('Slides picture edits cannot follow a different selection or write a blocked picture', async t => {
    const data = pictureRevision('v1');
    data.deck.slides[0].shapes.push({ ...shape([]), id: 3, drawing: { image: 0 } });
    const { byId, document, requests, input } = await openEditor(t, [data]);
    const [, editable, blocked] = byId('canvas').querySelectorAll('.selectable');
    editable.click();
    const command = slideCommands(document).command('picture-alt');
    byId('replace-image').click();
    blocked.click();
    command.run();
    assert.equal(byId('picture-tools').hidden, true);
    assert.equal(slideCommands(document).command('picture-crop'), undefined);
    const file = byId('image-file');
    Object.defineProperty(file, 'files', { value: [pictureFile(document.defaultView)] });
    file.dispatchEvent(new document.defaultView.Event('change'));
    await setImmediate();
    editable.click();
    byId('picture-alt').click();
    input('picture-alt-text', 'A sunset');
    blocked.click();
    assert.equal(byId('picture-apply').disabled, true);
    byId('picture-resume').click();
    assert.equal(byId('picture-alt-text').value, 'A sunset');
    assert.equal(byId('picture-apply').disabled, false);
    byId('picture-cancel').click();
    assert.deepEqual(requests, [get]);
});

test('Slides picture replacement discards a late file read after the selection changes', async t => {
    const { document, byId, requests } = await openEditor(t, [pictureRevision('v1')]);
    const window = document.defaultView;
    let finish;
    window.FileReader = class {
        readAsDataURL() {
            this.result = 'data:image/png;base64,' + picture;
            finish = () => this.onload();
        }
    };
    const [text, box] = byId('canvas').querySelectorAll('.selectable');
    box.click();
    byId('replace-image').click();
    const file = byId('image-file');
    Object.defineProperty(file, 'files', { value: [pictureFile(window)] });
    file.dispatchEvent(new window.Event('change'));
    text.click();
    box.click();
    finish();
    await setImmediate();
    assert.deepEqual(requests, [get]);
    assert.equal(byId('picture-tools').hidden, false);
});

test('Slides picture draft keeps alt text available to copy across a pending peer update', async t => {
    const initial = { ...pictureRevision('v1'), presenceScope: 'presence-deck' };
    const editor = await openEditor(t, [initial], { collaboration: true });
    const { byId, requests, input } = editor;
    byId('canvas').querySelector('img').closest('.shape').click();
    byId('picture-alt').click();
    input('picture-alt-text', 'Two birds at sunrise');
    await editor.advance(5000, 'v2');
    assert.equal(byId('picture-alt-text').value, 'Two birds at sunrise');
    assert.equal(byId('picture-alt-text').readOnly, true);
    assert.equal(byId('picture-apply').disabled, true);
    assert.equal(byId('save').disabled, true);
    editor.save();
    await setImmediate();
    assert.deepEqual(requests, [get]);
});

test('Slides picture crop respects rotation and flip, clamps, and recovers after a conflict', async t => {
    const editor = await openEditor(t, [pictureRevision('v1', { rotation: 90, flipHorizontal: true }), conflict()]);
    const { byId, document, requests } = editor;
    const canvas = byId('canvas');
    const pointer = drawingPointer(editor);
    canvas.querySelector('img').closest('.shape').click();
    byId('picture-crop').click();
    const layer = canvas.querySelector('.picture-crop');
    pointer('pointerdown', 150, 100, 1, layer.querySelector('[data-crop="left"]'));
    pointer('pointerup', 150, -800, 1, layer);
    byId('picture-apply').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), postEdit('v1', 'pictureCrop', 0, {
        shape: 2, crop: { left: .99999, top: 0, right: 0, bottom: 0 },
    }));
    assert.equal(byId('picture-apply').disabled, true);
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /left: 0.99999/);
    assert.equal(local.value.match(/Picture crop/g).length, 1);
    assert.match(original.value, /left: 0/);
});

function dragFile(target, type, transfer) {
    const { MouseEvent } = target.ownerDocument.defaultView;
    const event = new MouseEvent(type, { bubbles: true, cancelable: true, clientX: 120, clientY: 80 });
    event.dataTransfer = transfer;
    return target.dispatchEvent(event);
}

for (const mode of ['clipboard item', 'clipboard file', 'drop', 'ribbon paste']) {
    test(`Slides inserts a picture on the active slide from a ${mode} and supports Undo`, async t => {
        const [current, saved, undone] = [revision('v1'), proof(revision('v2')), proof(revision('v3'))];
        for (const data of [current, saved, undone]) {
            data.deck.slides.forEach((slide, index) => slide.slideId = 256 + index);
        }
        const position = mode === 'drop' ? { x: 25, y: 30 } : {};
        saved.deck.images = ['data:image/png;base64,' + picture];
        saved.deck.slides[1].shapes.push({ ...shape([]), id: 2, drawing: { image: 0 }, ...position });
        const editor = await openEditor(t, [current, saved, undone]);
        const { document, byId, requests } = editor;
        const window = document.defaultView;
        const canvas = byId('canvas');
        const file = pictureFile(window);
        if (mode === 'ribbon paste') {
            // A later copy from another application supersedes the local object.
            const box = canvas.querySelector('.selectable');
            box.focus();
            assert.equal(objectClipboard().dispatch(box, 'copy'), false);
        }
        byId('next').click();
        canvas.focus();
        if (mode === 'drop') {
            canvas.getBoundingClientRect = () => new window.DOMRect(20, 20, 400, 200);
            const transfer = { types: ['Files'], files: [] };
            assert.equal(dragFile(canvas, 'dragover', transfer), false);
            assert.equal(transfer.dropEffect, 'copy');
            transfer.files = [file];
            assert.equal(dragFile(editor.fields()[0], 'drop', transfer), false);
        } else if (mode === 'ribbon paste') {
            window.navigator.clipboard = {
                read: async () => [{ types: ['image/png'], getType: async type => type === 'image/png' && file }],
            };
            canvas.dispatchEvent(new window.Event('focusin', { bubbles: true }));
            assert.equal(byId('paste').disabled, false);
            byId('paste').click();
        } else {
            const transfer = mode === 'clipboard item' ? { items: [{ kind: 'file', getAsFile: () => file }] } : { files: [file] };
            assert.equal(objectClipboard().dispatch(document.body, 'paste', transfer), false);
        }
        for (let i = 0; i < 8 && requests.length < 2; i++) await setImmediate();
        await setImmediate();
        assert.deepEqual(requests, [get, postEdit('v1', 'insertImage', 1, { data: picture, ...position })]);
        assert.equal(canvas.querySelector('[data-selected] img').src, saved.deck.images[0]);
        byId('undo').click();
        await setImmediate();
        assert.deepEqual(requests.at(-1), restore('v2'));
        assert.equal(canvas.querySelector('img'), null);
    });
}

test('Slides leaves text paste and drag alone and rejects unsupported or oversized pictures', async t => {
    const editor = await openEditor(t, [revision('v1')]);
    const { byId, document, requests } = editor;
    const window = document.defaultView;
    const canvas = byId('canvas');
    const clipboard = objectClipboard();
    clipboard.entries.set('text/plain', 'Text');
    assert.equal(clipboard.dispatch(editor.fields()[0], 'paste', { files: [pictureFile(window)] }), true);
    assert.equal(clipboard.dispatch(canvas, 'paste'), true);
    assert.equal(dragFile(canvas, 'dragover', { types: ['text/plain'] }), true);
    assert.equal(dragFile(canvas, 'drop', { types: ['text/plain'] }), true);
    const unsupported = new window.File(['GIF89a'], 'picture.gif', { type: 'image/gif' });
    assert.equal(clipboard.dispatch(canvas, 'paste', { files: [unsupported] }), false);
    assert.equal(byId('notice').hidden, false);
    assert.match(byId('message').textContent, /PNG or JPEG/);
    byId('notice').hidden = true;
    const oversized = new window.File([new Uint8Array(1500000)], 'large.png', { type: 'image/png' });
    assert.equal(dragFile(canvas, 'drop', { files: [oversized] }), false);
    assert.equal(byId('notice').hidden, false);
    assert.match(byId('message').textContent, /1.4 MiB/);
    assert.deepEqual(requests, [get]);
});

test('Slides blocks file navigation on a read-only canvas and never inserts there', async t => {
    const editor = await openEditor(t, [{ ...revision('v1'), canWrite: false }], { status: 'Read-only' });
    const canvas = editor.byId('canvas');
    const transfer = { types: ['Files'], files: [pictureFile(editor.document.defaultView)] };
    assert.equal(dragFile(canvas, 'dragover', transfer), false);
    assert.equal(transfer.dropEffect, 'none');
    assert.equal(dragFile(canvas, 'drop', transfer), false);
    objectClipboard().dispatch(canvas, 'paste', transfer);
    await setImmediate();
    assert.deepEqual(editor.requests, [get]);
});

test('Slides discards a pasted picture if the user switches slides while it loads', async t => {
    const editor = await openEditor(t, [revision('v1')]);
    const { byId, document, requests } = editor;
    const window = document.defaultView;
    const file = pictureFile(window);
    assert.equal(objectClipboard().dispatch(byId('canvas'), 'paste', { files: [file] }), false);
    byId('next').click();
    for (let i = 0; i < 8 && byId('insert-image').disabled; i++) await setImmediate();
    assert.equal(byId('insert-image').disabled, false);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.deepEqual(requests, [get]);
});

function objectCopyRevision(destination) {
    const data = identifiedRevision('v2');
    data.deck.slides[destination].shapes.push({ ...shape([firstSlide[1]]), id: 8, x: 12, y: 12 });
    return data;
}

for (const mode of ['toolbar', 'ctrlKey', 'metaKey', 'menu']) {
    test(`Slides duplicates a selected object using ${mode} and focuses the new object`, async t => {
        const editor = await openEditor(t, [identifiedRevision('v1'), objectCopyRevision(0)], { collaboration: true });
        const { byId, document, key, requests } = editor;
        const button = byId('duplicate-object');
        assert.equal(button.disabled, true);
        const box = byId('canvas').querySelector('.selectable');
        box.focus();
        assert.equal(button.disabled, false);
        if (mode === 'toolbar') {
            button.focus();
            button.click();
        } else if (mode === 'menu') {
            assert.equal(rightClick(box), false);
            slideMenuItems(document).get('Duplicate object').click();
        } else assert.equal(key(box, 'd', { [mode]: true }), false);
        await setImmediate();
        assert.deepEqual(requests, [get, postEdit('v1', 'copyObject', 0, { shape: 1 })]);
        const [original, copy] = byId('canvas').querySelectorAll('.selectable');
        assert.equal(original.hasAttribute('data-selected'), false);
        assert.equal(copy.hasAttribute('data-selected'), true);
        assert.equal(document.activeElement, copy);
    });
}

for (const mode of ['menu', 'clipboard', 'html', 'palette', 'ribbon']) {
    test(`Slides copies from one slide and pastes on another using ${mode}`, async t => {
        const editor = await openEditor(t, [identifiedRevision('v1'), objectCopyRevision(1)], { collaboration: true });
        const { byId, document, requests } = editor;
        const box = byId('canvas').querySelector('.selectable');
        const destination = byId('thumbnails').children[1];
        if (mode === 'palette') {
            box.focus();
            const { command, suggested, destinations } = slideCommands(document);
            assert.ok(suggested.includes(byId('duplicate-object')));
            assert.ok(suggested.includes('object-bounds'));
            command('copy-object').run();
            destinations[1].run();
            command('deleteObject').run();
            slideCommands(document).command('paste-object').run();
        } else if (mode === 'menu') {
            rightClick(box);
            slideMenuItems(document).get('Copy').click();
            rightClick(destination);
            slideMenuItems(document).get('Paste object').click();
        } else if (mode === 'ribbon') {
            box.focus();
            assert.equal(byId('cut').disabled, true);
            assert.equal(byId('copy').disabled, false);
            byId('copy').click();
            destination.focus();
            destination.click();
            assert.equal(byId('paste').disabled, false);
            byId('paste').click();
        } else {
            const clipboard = objectClipboard();
            box.focus();
            assert.equal(clipboard.dispatch(box, 'copy'), false);
            assert.ok(clipboard.entries.get('application/x-cellbridge-slide-object'));
            assert.ok(!clipboard.entries.get('text/html').includes(firstSlide[1]));
            if (mode === 'html') clipboard.entries.delete('application/x-cellbridge-slide-object');
            destination.focus();
            destination.click();
            assert.equal(clipboard.dispatch(document.body, 'paste', { files: [pictureFile(document.defaultView)] }), false);
        }
        await setImmediate();
        assert.deepEqual(requests, [get, postEdit('v1', 'copyObject', 0, { shape: 1, target: 1 })]);
        assert.equal(byId('position').value, 'Slide 2 of 3');
        assert.deepEqual(editor.values(), [secondSlide[1], firstSlide[1]]);
        assert.equal(document.activeElement, byId('canvas').querySelectorAll('.selectable')[1]);
        assert.ok(document.activeElement.hasAttribute('data-selected'));
    });
}

test('Slides uses the Home clipboard for a text selection and records cut and paste in Undo', async t => {
    const { document, byId, fields, requests } = await openEditor(t, [revision('v1')]);
    const window = document.defaultView;
    let text;
    window.navigator.clipboard = {
        writeText: async value => { text = value; },
        readText: async () => text,
    };
    const [field] = fields();
    field.focus();
    field.setSelectionRange(1, 4);
    field.dispatchEvent(new window.Event('select', { bubbles: true }));
    assert.equal(byId('copy').disabled, false);
    assert.equal(byId('cut').disabled, false);
    byId('copy').click();
    await setImmediate();
    assert.equal(text, 'itl');
    assert.equal(field.value, 'Title');
    byId('cut').click();
    await setImmediate();
    assert.equal(field.value, 'Te');
    assert.equal(document.activeElement, field);
    assert.equal(byId('cut').disabled, true);
    assert.equal(byId('undo').disabled, false);
    text = 'op\r\nlin';
    byId('paste').click();
    await setImmediate();
    assert.equal(field.value, 'Top\nline');
    assert.equal(field.selectionStart, 7);
    byId('undo').click();
    assert.equal(field.value, 'Te');
    byId('undo').click();
    assert.equal(field.value, 'Title');
    assert.deepEqual([field.selectionStart, field.selectionEnd], [1, 4]);
    assert.deepEqual(requests, [get]);
});

test('Slides preserves text on denied clipboard access and ignores a late paste after navigation', async t => {
    const { document, byId, fields, requests } = await openEditor(t, [revision('v1')]);
    const window = document.defaultView;
    const [field] = fields();
    field.focus();
    field.select();
    field.dispatchEvent(new window.Event('select', { bubbles: true }));
    assert.ok(['cut', 'copy', 'paste'].every(id => byId(id).disabled));
    const pending = Promise.withResolvers();
    window.navigator.clipboard = {
        writeText: async () => { throw new Error('Permission denied'); },
        readText: () => pending.promise,
    };
    field.dispatchEvent(new window.Event('select', { bubbles: true }));
    byId('cut').click();
    await setImmediate();
    assert.equal(field.value, 'Title');
    assert.match(byId('object-command-status').textContent, /keyboard shortcut/);
    byId('paste').click();
    byId('next').click();
    pending.resolve('Wrong slide');
    await setImmediate();
    assert.equal(fields()[0].value, 'Another slide');
    byId('previous').click();
    assert.equal(fields()[0].value, 'Title');
    assert.deepEqual(requests, [get]);
});

test('Slides undoes and redoes pasted objects across saved text and formatting on the copy', async t => {
    const pasted = version => proof({ ...objectCopyRevision(1), version, csrfToken: 'token-' + version });
    const edited = pasted('v3');
    Object.assign(edited.deck.slides[1].shapes[1].paragraphs[0], { text: 'New caption', format: { bold: true } });
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [identifiedRevision('v1'), pasted('v2'), edited, () => pending.promise,
        proof(identifiedRevision('v5')), pasted('v6')], { collaboration: true });
    const { byId, requests } = editor;
    const clipboard = objectClipboard();
    const box = byId('canvas').querySelector('.selectable');
    box.focus();
    clipboard.dispatch(box, 'copy');
    byId('next').click();
    byId('canvas').focus();
    clipboard.dispatch(byId('canvas'), 'paste');
    await setImmediate();
    const copy = editor.fields()[1];
    copy.focus();
    copy.setSelectionRange(1, 4, 'backward');
    const { InputEvent } = editor.document.defaultView;
    copy.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, inputType: 'insertText' }));
    copy.value = 'New caption';
    copy.setSelectionRange(3, 3);
    copy.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
    byId('bold').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(requests.at(-1), chained(post('v2',
        { slide: 1, shape: 8, paragraph: 0, text: 'New caption', format: { bold: true } })));
    byId('undo').click();
    byId('undo').click();
    assert.equal(editor.values()[1], firstSlide[1]);
    assert.deepEqual([copy.selectionStart, copy.selectionEnd, copy.selectionDirection], [1, 4, 'backward']);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), chained(post('v3',
        { slide: 1, shape: 8, paragraph: 0, text: firstSlide[1], format: { bold: false } })));
    assert.ok(!byId('undo').disabled && !byId('redo').disabled && editor.fields()[1].readOnly);
    pending.resolve(Response.json(pasted('v4')));
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v4', 'v2'));
    assert.deepEqual(editor.values(), [secondSlide[1]]);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v5'));
    assert.equal(byId('canvas').querySelector('[data-selected] textarea'), editor.fields()[1]);
    byId('redo').click();
    byId('redo').click();
    assert.deepEqual(editor.values(), [secondSlide[1], 'New caption']);
    assert.equal(editor.fields()[1].selectionStart, 3);
    assert.equal(byId('bold').getAttribute('aria-pressed'), 'true');
    assert.equal(byId('redo').disabled, true);
});

test('Slides restores a deleted slide and the text history on it, then redoes the deletion', async t => {
    const edited = version => identifiedRevision(version, [firstSlide, [257, 'Edited'], thirdSlide]);
    const deleted = version => proof(identifiedRevision(version, [firstSlide, thirdSlide]));
    const editor = await openEditor(t, [identifiedRevision('v1'), edited('v2'), deleted('v3'),
        proof(edited('v4')), deleted('v5')], { collaboration: true, confirm: () => assert.fail('Unexpected prompt') });
    const { byId } = editor;
    byId('next').click();
    editor.edit(0, 'Edited');
    slideCommands(editor.document).command('delete-slide').run();
    await setImmediate();
    const rail = byId('thumbnails');
    const [first, third] = rail.children;
    const thirdPreview = third.querySelector('.shape');
    assert.deepEqual(editor.values(), ['Third slide']);
    byId('undo').click();
    await setImmediate();
    assert.equal(rail.children[0], first);
    assert.equal(rail.children[2], third);
    assert.deepEqual(editor.values(), ['Edited']);
    byId('undo').click();
    assert.deepEqual(editor.values(), ['Second slide']);
    byId('redo').click();
    byId('redo').click();
    await setImmediate();
    assert.deepEqual([...rail.children], [first, third]);
    assert.equal(third.querySelector('.shape'), thirdPreview);
    assert.deepEqual(editor.values(), ['Third slide']);
    assert.deepEqual(editor.requests, [get, post('v1', { ...change(0, 'Edited'), slide: 1 }),
        postEdit('v2', 'slideDelete', 1), restore('v3'), restore('v4')]);
});

test('Slides blocks restores during peer refresh and drops the stale proof before saving again', async t => {
    const peer = Promise.withResolvers();
    const editor = await openEditor(t, [identifiedRevision('v1'), proof(objectCopyRevision(0)), () => peer.promise,
        identifiedRevision('v4', [[256, 'Local'], secondSlide, thirdSlide])], { collaboration: true });
    const { byId, requests } = editor;
    byId('canvas').querySelector('.selectable').focus();
    byId('duplicate-object').click();
    await setImmediate();
    assert.equal(byId('undo').disabled, false);
    await editor.advance(5000, 'v3');
    assert.equal(byId('undo').disabled, true);
    editor.key(byId('canvas'), 'z', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'copyObject', 0, { shape: 1 }), get]);
    peer.resolve(Response.json(identifiedRevision('v3')));
    await setImmediate();
    assert.equal(byId('undo').disabled, true);
    editor.edit(0, 'Local');
    editor.save();
    await setImmediate();
    assert.deepEqual(requests.at(-1), post('v3', change(0, 'Local')));
});

test('Slides keeps local gestures but drops older restores after a text save resets history', async t => {
    const reset = objectCopyRevision(0);
    Object.assign(reset, { version: 'v3', csrfToken: 'token-v3', historyReset: true });
    reset.deck.slides[0].shapes[0].paragraphs[0].text = 'Updated';
    const editor = await openEditor(t, [identifiedRevision('v1'), proof(objectCopyRevision(0)), reset],
        { collaboration: true });
    const { byId } = editor;
    byId('canvas').querySelector('.selectable').focus();
    byId('duplicate-object').click();
    await setImmediate();
    editor.edit(0, 'Updated');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), chained(post('v2', change(0, 'Updated'))));
    byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide', 'First slide']);
    assert.equal(byId('undo').disabled, true);
    assert.equal(byId('redo').disabled, false);
});

test('Slides keeps only the new chain after a reset and lets editing continue after a pruned restore', async t => {
    const reset = proof(identifiedRevision('v3', [secondSlide, thirdSlide]));
    reset.historyReset = true;
    const pruned = Response.json({ error: 'The revision is no longer available.' }, { status: 410 });
    const editor = await openEditor(t, [identifiedRevision('v1'), proof(objectCopyRevision(0)), reset,
        proof({ ...objectCopyRevision(0), version: 'v4', csrfToken: 'token-v4' }), pruned], { collaboration: true });
    const { byId } = editor;
    byId('canvas').querySelector('.selectable').focus();
    byId('duplicate-object').click();
    await setImmediate();
    editor.menuAction('slide-actions', 'Delete slide');
    await setImmediate();
    byId('undo').click();
    await setImmediate();
    assert.equal(byId('undo').disabled, true);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'copyObject', 0, { shape: 1 }),
        chained(postEdit('v2', 'slideDelete', 0)), restore('v3'), restore('v4')]);
    assert.match(byId('message').textContent, /no longer available/);
    assert.equal(byId('redo').disabled, true);
    assert.equal(editor.fields()[0].readOnly, false);
    editor.edit(0, 'New branch');
    assert.equal(byId('undo').disabled, false);
});

test('Slides can paste the same object again after its own successful paste', async t => {
    const first = objectCopyRevision(1);
    const second = structuredClone(first);
    second.version = 'v3';
    second.deck.slides[2].shapes.push({ ...shape([firstSlide[1]]), id: 9 });
    const editor = await openEditor(t, [identifiedRevision('v1'), first, second], { collaboration: true });
    const { byId, requests } = editor;
    const clipboard = objectClipboard();
    const canvas = byId('canvas');
    editor.fields()[0].focus();
    canvas.focus();
    assert.equal(clipboard.dispatch(canvas, 'copy'), false);
    for (const index of [1, 2]) {
        byId('thumbnails').children[index].click();
        canvas.focus();
        // Chromium can dispatch at the collapsed selection inside the focused canvas.
        assert.equal(clipboard.dispatch(index === 1 ? canvas.querySelector('.paragraph') : canvas, 'paste'), false);
        await setImmediate();
        assert.equal(requests.length, index + 1);
        assert.deepEqual(requests.at(-1), postEdit('v' + index, 'copyObject', 0, { shape: 1, target: index }));
    }
});

test('Slides rejects stale and unrelated object clipboard markers and ignores unselected objects', async t => {
    const data = identifiedRevision('v1');
    data.deck.slides[0].shapes.push({ ...shape([]), id: 2 });
    const editor = await openEditor(t, [data, identifiedRevision('v2')], { collaboration: true });
    const { byId, key, requests } = editor;
    const [box, other] = byId('canvas').querySelectorAll('.selectable');
    const clipboard = objectClipboard();
    box.focus();
    other.focus();
    assert.equal(clipboard.dispatch(other, 'copy'), true);
    assert.equal(key(other, 'd', { ctrlKey: true }), true);
    box.focus();
    assert.equal(clipboard.dispatch(box, 'copy'), false);
    assert.equal(objectClipboard().dispatch(box, 'paste'), true);
    assert.equal(clipboard.dispatch(box, 'paste'), true);
    assert.equal(clipboard.dispatch(box, 'copy'), false);
    await editor.advance(15000, 'v2');
    assert.equal(clipboard.dispatch(byId('canvas'), 'paste'), false);
    assert.match(byId('object-command-status').textContent, /changed.*copy.*again/i);
    rightClick(byId('canvas'));
    assert.equal(isMenuItemDisabled(slideMenuItems(editor.document).get('Paste object')), true);
    assert.deepEqual(requests, [get, get]);
});

test('Slides restores paint without losing a draft or the text selection, and respects a read-only result', async t => {
    const painted = version => {
        const data = proof(identifiedRevision(version));
        data.deck.slides[0].background = '#ABCDEF';
        return data;
    };
    const editor = await openEditor(t, [identifiedRevision('v1'), painted('v2'),
        proof(identifiedRevision('v3')), { ...painted('v4'), canEdit: false }], { collaboration: true });
    const { byId, document } = editor;
    editor.menuAction('slide-actions', 'Slide background…');
    editor.input('slide-paint-hex', '#abcdef');
    byId('slide-paint-tools').querySelector('.editor-color-custom button').click();
    await setImmediate();
    editor.menuAction('slide-actions', 'Slide background…');
    editor.input('slide-paint-hex', '#123456');
    byId('undo').click();
    await setImmediate();
    assert.equal(editor.requests.length, 2);
    assert.equal(byId('slide-paint-hex').value, '#123456');
    byId('slide-paint-close').click();
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(1, 4, 'backward');
    editor.key(field, 'z', { ctrlKey: true });
    await setImmediate();
    const [restored] = editor.fields();
    assert.equal(document.activeElement, restored);
    assert.deepEqual([restored.selectionStart, restored.selectionEnd, restored.selectionDirection], [1, 4, 'backward']);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'background', 0, { color: '#ABCDEF' }),
        restore('v2'), restore('v3')]);
    assert.ok(byId('undo').disabled && byId('redo').disabled);
    assert.equal(byId('save-status').textContent, 'Read-only');
});

function roundedRevision(version, cornerRadius) {
    const data = presenceRevision(version);
    data.deck.slides[0].shapes[0].drawing = {
        geometry: 'roundRect', fill: '#112233', strokeWidth: 0, cornerRadius,
    };
    return data;
}

test('Slides previews the corner handle, cancels cleanly and saves the radius on release', async t => {
    const initial = roundedRevision('v1', 10), saved = roundedRevision('v2', 30);
    const editor = await openEditor(t, [initial, saved], { collaboration: true });
    const canvas = editor.byId('canvas');
    const { Event, PointerEvent } = editor.document.defaultView;
    editor.fields()[0].click();
    const selector = '[data-handle="radius"]';
    const handle = canvas.querySelector(selector);
    const rect = canvas.querySelector('.shape-drawing > rect');
    const pointer = type => handle.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerId: 1 }));
    for (const cancel of ['pointercancel', 'lostpointercapture', 'blur', 'window blur', 'Escape']) {
        handle.focus();
        pointer('pointerdown');
        handle.value = '30';
        handle.dispatchEvent(new Event('input'));
        assert.equal(rect.getAttribute('rx'), '15');
        if (cancel === 'Escape') editor.key(handle, cancel);
        else if (cancel === 'blur') handle.blur();
        else if (cancel === 'window blur') editor.document.defaultView.dispatchEvent(new Event('blur'));
        else pointer(cancel);
        assert.equal(rect.getAttribute('rx'), '5');
        assert.equal(handle.value, '10');
        assert.deepEqual(editor.requests, [get]);
    }
    pointer('pointerdown');
    handle.value = '30';
    handle.dispatchEvent(new Event('input'));
    pointer('pointerup');
    pointer('lostpointercapture');
    handle.dispatchEvent(new Event('change'));
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'cornerRadius', 0, { shape: 1, cornerRadius: 30 })]);
    assert.equal(canvas.querySelector(selector).value, '30');
});

for (const end of ['pointerup', 'lostpointercapture']) {
    test(`Slides defers a peer refresh during a radius drag until ${end}`, async t => {
        const editor = await openEditor(t, [roundedRevision('v1', 10), roundedRevision('v2', 20)], { collaboration: true });
        const { PointerEvent, Event } = editor.document.defaultView;
        editor.fields()[0].click();
        const handle = editor.byId('canvas').querySelector('[data-handle="radius"]');
        const pointer = type => handle.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerId: 1 }));
        pointer('pointerdown');
        handle.value = '30';
        handle.dispatchEvent(new Event('input'));
        await editor.advance(5000, 'v2');
        assert.deepEqual(editor.requests, [get]);
        assert.ok(handle.isConnected);
        assert.equal(handle.value, '30');
        pointer(end);
        await setImmediate();
        assert.equal(handle.value, '10');
        if (end === 'pointerup') assert.match(editor.byId('message').textContent, /presentation changed/i);
        await editor.advance(5000);
        assert.equal(editor.snapshot().version, 'v2');
        assert.deepEqual(editor.requests, [get, get]);
    });
}

test('Slides anchors colors to objects and slides and submits fill, outline and background edits', async t => {
    const data = revision('v1');
    const [slide] = data.deck.slides;
    slide.background = '#bbccdd';
    data.deck.slides[1].background = '#AABBCC';
    slide.shapes[0].drawing = { geometry: 'rect', fill: '#112233', stroke: '#778899', strokeWidth: 1 };
    const revisions = [data];
    for (const [field, value] of [['fill', '#107349'], ['fill', null], ['stroke', '#107349'], ['stroke', null],
        ['background', '#107349'], ['background', null]]) {
        const next = structuredClone(revisions.at(-1));
        next.version = 'v' + (revisions.length + 1);
        next.csrfToken = 'token-' + next.version;
        const [slide] = next.deck.slides;
        (field === 'background' ? slide : slide.shapes[0].drawing)[field] = value;
        revisions.push(next);
    }
    const editor = await openEditor(t, revisions);
    const { byId, document, requests } = editor;
    const panel = byId('slide-paint-tools');
    const expected = [get];
    for (const [label, kind, color, reset] of [
        ['Shape fill', 'shapeFill', '#112233', 'No fill'],
        ['Shape outline', 'shapeOutline', '#778899', 'No outline'],
        ['Slide background', 'background', '#bbccdd', 'Reset background'],
    ]) {
        for (const clear of [false, true]) {
            const anchor = kind === 'background' ? byId('thumbnails').firstElementChild : byId('canvas').querySelector('.selectable');
            anchor.getBoundingClientRect = () => ({ top: 100, bottom: 150, left: 100, right: 180 });
            rightClick(anchor);
            const tool = document.querySelector(`[data-slide-paint="${kind}"]`);
            assert.equal(tool.disabled, false);
            if (clear) {
                editor.key(document.activeElement, 'Escape');
                tool.click();
                assert.equal(tool.getAttribute('aria-expanded'), 'true');
            } else {
                slideMenuItems(document).get(label + '…').click();
                assert.equal(panel.style.left, '185px');
            }
            assert.ok(panel.open && panel.hasAttribute('data-editor-panel'));
            assert.ok(document.activeElement.matches('.editor-color-swatch'));
            assert.equal(byId('slide-paint-label').textContent, label);
            assert.equal(byId('slide-paint-hex').value.toLowerCase(), clear ? '#107349' : color);
            assert.equal(byId('slide-paint-reset').textContent, reset);
            const recent = [...panel.querySelectorAll('[aria-label="Recent colors"] [data-color]')].map(b => b.dataset.color);
            if (kind === 'background') {
                assert.deepEqual(recent, clear ? ['#107349', '#aabbcc'] : ['#107349', '#bbccdd', '#aabbcc']);
            } else assert.ok(!recent.includes('#aabbcc'));
            if (clear) byId('slide-paint-reset').click();
            else panel.querySelector('[data-color="#107349"]').click();
            assert.equal(tool.getAttribute('aria-expanded'), 'false');
            await setImmediate();
            expected.push(postEdit('v' + expected.length, kind, 0,
                { ...(kind !== 'background' && { shape: 1 }), color: clear ? 'none' : '#107349' }));
            assert.deepEqual(requests, expected);
            assert.equal(panel.open, false);
        }
    }
});

function artworkRevision(version, drawing) {
    const data = proof(revision(version));
    data.deck.slides = [{ slideId: 256, shapes: [{ ...shape([]), drawing: { geometry: 'rect', rotation: 0, ...drawing } }] }];
    return data;
}

test('Slides gradient edits preserve ordered stops and alpha, preview, undo and switch to solid', async t => {
    const gradient = { angle: 12.5, scaled: true, stops: [
        { offset: 0, color: '#123456' }, { offset: .12345, color: '#00ff0080' }, { offset: 1, color: '#12345640' },
    ] };
    const changed = { angle: 315, scaled: false, stops: [
        gradient.stops[0], { offset: .32123, color: '#10734980' }, gradient.stops[2],
    ] };
    const before = { canEditGradient: true, gradient };
    const editor = await openEditor(t, [artworkRevision('v1', before),
        artworkRevision('v2', { ...before, gradient: changed }), artworkRevision('v3', before),
        artworkRevision('v4', { canEditGradient: true, fill: '#2058AE' })]);
    const { document, byId, requests, input, controlValue } = editor;
    const fill = document.querySelector('[data-slide-paint="shapeFill"]');
    const stop = root => byId(root).querySelectorAll('.shape-drawing stop')[1];
    rightClick(byId('canvas').querySelector('.shape'));
    slideMenuItems(document).get('Shape fill…').click();
    assert.equal(document.activeElement, byId('gradient-angle'));
    assert.equal(byId('gradient-angle').value, '12.5');
    assert.equal(byId('gradient-stop').length, 3);
    controlValue('gradient-stop', '1');
    assert.equal(byId('gradient-position').value, '12.345');
    assert.equal(byId('gradient-opacity').value, '50.2');
    assert.equal(unloadBlocked(editor), false);
    byId('gradient-color').click();
    byId('editor-color-palette').querySelector('[data-color="#107349"]').click();
    assert.equal(stop('canvas').getAttribute('stop-color'), '#10734980');
    assert.equal(stop('thumbnails').getAttribute('stop-color'), '#00ff0080');
    input('gradient-position', '32.123');
    input('gradient-angle', '315');
    byId('gradient-scaled').click();
    assert.equal(unloadBlocked(editor), true);
    byId('gradient-apply').click();
    await setImmediate();
    assert.equal(stop('thumbnails').getAttribute('offset'), '0.32123');
    byId('undo').click();
    await setImmediate();
    assert.equal(stop('canvas').getAttribute('stop-color'), '#00ff0080');
    byId('canvas').querySelector('.shape').click();
    fill.click();
    byId('slide-fill-solid').click();
    byId('slide-paint-palette').querySelector('[data-color="#2058ae"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get,
        chained(postEdit('v1', 'shapeGradient', 0, { slideId: 256, shape: 1, gradient: changed })),
        restore('v2'), chained(postEdit('v3', 'shapeFill', 0, { shape: 1, color: '#2058AE' }))]);
});

test('Slides gradient drafts guard invalid fields, stop count and selection changes and cancel the preview', async t => {
    const data = artworkRevision('v1', { canEditGradient: true, fill: '#204060' });
    data.deck.slides[0].shapes.push({ ...shape([]), id: 2 });
    const editor = await openEditor(t, [data]);
    const { byId, document, input, requests, key } = editor;
    const [first, second] = byId('canvas').querySelectorAll('.shape');
    first.focus();
    slideCommands(document).command('shape-gradient').run();
    assert.equal(byId('gradient-color').value, '#204060');
    assert.equal(byId('gradient-remove').disabled, true);
    byId('gradient-add').click();
    assert.equal(byId('gradient-position').value, '50');
    input('gradient-opacity', '25');
    assert.match(first.querySelectorAll('stop')[1].getAttribute('stop-color'), /40$/);
    byId('gradient-remove').click();
    assert.equal(byId('gradient-stop').length, 2);
    for (let n = 2; n < 32; n++) byId('gradient-add').click();
    assert.equal(byId('gradient-add').disabled, true);
    assert.equal(byId('gradient-stop').length, 32);
    for (const [field, value] of [['position', '100'], ['angle', '360'], ['opacity', '-1']]) {
        const id = 'gradient-' + field;
        const previous = byId(id).value;
        input(id, value);
        assert.equal(byId('gradient-apply').disabled, true);
        assert.ok(byId('gradient-error').textContent);
        input(id, previous);
    }
    second.click();
    assert.equal(byId('slide-paint-tools').open, true);
    byId('gradient-apply').click();
    assert.match(byId('object-command-status').textContent, /selection changed/i);
    key(byId('gradient-angle'), 'Escape');
    assert.equal(unloadBlocked(editor), false);
    assert.equal(first.querySelector('linearGradient'), null);
    assert.deepEqual(requests, [get]);
});

test('Slides gradient and flip permissions can target a group member without unlocking other actions', async t => {
    const data = artworkRevision('v1', { canFlip: true, canEditGradient: true, fill: '#112233' });
    const member = data.deck.slides[0].shapes[0];
    Object.assign(member, { groupPath: [8], groupMatrix: { a: 1, b: 0, c: 0, d: 1 } });
    data.deck.slides[0].shapes.push({ ...member, id: 2, drawing: { geometry: 'rect', fill: '#AABBCC' } });
    const { document, byId, requests } = await openEditor(t, [data]);
    const [editable, locked] = byId('canvas').querySelectorAll('.shape');
    assert.equal(locked.classList.contains('selectable'), false);
    editable.click();
    assert.equal(byId('canvas').querySelector('.object-handle'), null);
    byId('object-actions').click();
    const items = slideMenuItems(document);
    assert.deepEqual([...items.keys()], ['Shape fill…', 'Flip horizontal', 'Flip vertical']);
    items.get('Shape fill…').click();
    assert.equal(byId('slide-fill-modes').hidden, true);
    assert.equal(byId('slide-gradient').hidden, false);
    byId('gradient-cancel').click();
    assert.deepEqual(requests, [get]);
});

test('Slides flip commands toggle each axis by slide ID from menus and search, respecting capabilities', async t => {
    const first = { canFlip: true, fill: '#204060' };
    const flipped = { ...first, flipHorizontal: true };
    const editor = await openEditor(t, [artworkRevision('v1', first), artworkRevision('v2', flipped),
        artworkRevision('v3', { ...flipped, flipVertical: true }),
        artworkRevision('v4', { gradient: { angle: 0, scaled: false,
            stops: [{ offset: 0, color: '#000000' }, { offset: 1, color: '#FFFFFF' }] } })]);
    const { document, requests, byId } = editor;
    const box = () => byId('canvas').querySelector('.shape');
    box().focus();
    assert.equal(slideCommands(document).command('shape-gradient'), undefined);
    assert.ok(editor.menuAction('object-actions', 'Flip horizontal'));
    await setImmediate();
    assert.match(box().style.transform, /scale\(-1, 1\)/);
    slideCommands(document).command('flip-vertical').run();
    await setImmediate();
    assert.match(box().style.transform, /scale\(-1, -1\)/);
    rightClick(box());
    slideMenuItems(document).get('Flip horizontal').click();
    await setImmediate();
    rightClick(box());
    assert.equal(slideMenuItems(document).has('Flip vertical'), false);
    assert.equal(slideCommands(document).command('flip-horizontal'), undefined);
    assert.equal(document.querySelector('[data-slide-paint="shapeFill"]').disabled, true);
    assert.deepEqual(requests, [get, ...['horizontal', 'vertical', 'horizontal'].map((type, i) =>
        chained(postEdit('v' + (i + 1), 'flip', 0, { shape: 1, slideId: 256, type })))]);
});

test('Slides closes clean panels without redirecting outside focus and opens cell text on the slide', async t => {
    const editor = await openEditor(t, [tableDraftRevision('v1')]);
    const { byId, document, key, requests } = editor;
    for (const [tab, trigger, menuItem, id, field] of [
        ['Home', 'insert-shape', 'Customize shape…', 'shape-dialog', 'shape-type'],
        ['Insert', 'insert-table', null, 'table-dialog', 'table-rows'],
        ['Home', 'slide-actions', 'Slide background…', 'slide-paint-tools', '.editor-color-swatch'],
    ]) {
        const ribbon = document.defaultView.CellBridgeRibbon;
        ribbon.select(tab);
        const anchor = ribbon.anchor(byId(trigger));
        const open = () => {
            anchor.click();
            if (menuItem) slideMenuItems(document).get(menuItem).click();
        };
        const panel = byId(id);
        anchor.getBoundingClientRect = () => ({ top: 60, bottom: 92, left: 90, right: 150 });
        open();
        assert.equal(anchor.closest('[hidden]'), null);
        assert.ok(panel.open && panel.hasAttribute('data-editor-panel'));
        assert.equal(panel.style.top, '97px');
        const focused = field.startsWith('.') ? panel.querySelector(field) : byId(field);
        assert.equal(document.activeElement, focused);
        key(focused, 'Escape');
        assert.equal(panel.open, false);
        assert.equal(document.activeElement, byId('canvas'));
        open();
        byId('next').focus();
        assert.equal(panel.open, false);
        assert.equal(document.activeElement, byId('next'));
    }
    const first = byId('canvas').querySelector('td');
    rightClick(first);
    slideMenuItems(document).get('Edit cell').click();
    assert.equal(byId('cell-text').parentElement, first);
    assert.equal(document.activeElement, byId('cell-text'));
    editor.input('cell-text', 'Keep my draft');
    key(byId('cell-text'), 'Escape');
    assert.equal(byId('cell-text'), null);
    assert.equal(first.textContent, 'First');
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(requests, [get]);
});

test('Slides keeps pending color and size edits off a newly selected object', async t => {
    const data = revision('v1');
    data.deck.slides[0].shapes.push({ ...shape([]), id: 2 });
    const editor = await openEditor(t, [data]);
    const { byId, document, key, requests } = editor;
    const [first, second] = byId('canvas').querySelectorAll('.selectable');
    rightClick(first);
    slideMenuItems(document).get('Shape fill…').click();
    editor.input('slide-paint-hex', '#abc123');
    second.click();
    assert.ok(byId('slide-paint-tools').open);
    assert.equal(unloadBlocked(editor), true);
    byId('slide-paint-tools').querySelector('.editor-color-custom button').click();
    assert.match(byId('object-command-status').textContent, /selection changed/i);
    assert.equal(byId('slide-paint-hex').value, '#abc123');
    key(byId('slide-paint-hex'), 'Escape');
    assert.equal(unloadBlocked(editor), false);
    rightClick(first);
    slideMenuItems(document).get('Size and position').click();
    const bounds = byId('object-bounds-dialog');
    bounds.querySelector('[name="width"]').value = '35';
    second.click();
    bounds.querySelector('[value="apply"]').click();
    assert.ok(bounds.open);
    assert.match(bounds.querySelector('.dialog-error').textContent, /selection changed/i);
    assert.deepEqual(requests, [get]);
});

test('Slides rejects chart and insert panel submissions after switching slides', async t => {
    const editor = await openEditor(t, [chartPointRevision('v1')]);
    const { byId, requests } = editor;
    openPointChart(editor).querySelector('button').click();
    const chart = byId('chart-pane');
    assert.equal(chart.hidden, false);
    editor.input('chart-point-value', '1');
    byId('previous').click();
    editor.key(editor.byId('chart-point-value'), 'Enter');
    assert.equal(chart.hidden, false);
    assert.match(byId('chart-point-status').textContent, /original chart/);
    assert.equal(byId('chart-point-value').value, '1');
    byId('chart-point-cancel').click();
    assert.equal(chart.hidden, true);
    byId('insert-table').click();
    editor.input('table-rows', '7');
    byId('previous').click();
    const table = byId('table-dialog');
    table.querySelector('[value="apply"]').click();
    assert.ok(table.open);
    assert.equal(byId('table-rows').value, '7');
    assert.match(table.querySelector('.dialog-error').textContent, /selection changed/i);
    assert.deepEqual(requests, [get]);
});

test('Slides leaves context-menu and duplication shortcuts native inside slide text', async t => {
    const editor = await openEditor(t, [identifiedRevision('v1')], { collaboration: true });
    const [field] = editor.fields();
    const clipboard = objectClipboard();
    const box = field.closest('.selectable');
    box.focus();
    assert.equal(clipboard.dispatch(box, 'copy'), false);
    field.focus();
    field.setSelectionRange(0, 5);
    assert.equal(clipboard.dispatch(field, 'paste'), true);
    assert.equal(clipboard.dispatch(field, 'copy'), true);
    assert.equal(clipboard.dispatch(box, 'paste'), true);
    assert.equal(rightClick(field), true);
    assert.equal(editor.key(field, 'F10', { shiftKey: true }), true);
    assert.equal(editor.key(field, 'ContextMenu'), true);
    assert.equal(editor.key(field, 'd', { ctrlKey: true }), true);
    assert.equal(editor.key(field, 'd', { metaKey: true }), true);
    assert.equal(openSlideMenu(editor.document), undefined);
    assert.equal(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [0, 5]);
    assert.deepEqual(editor.requests, [get]);
});

for (const canResize of [true, false]) {
    test(`Slides opens grouped shape actions with ${canResize ? 'size and position' : 'position only'}`, async t => {
        const page = (version, x) => {
            const data = groupedRevision(version, ['Release heading', 'Detail', 'Footer', 'Another slide']);
            const slide = data.deck.slides[0];
            slide.slideId = 256;
            Object.assign(slide.shapes[0], { x, y: 80, groupTransform: { canMove: true, canResize } });
            return data;
        };
        const editor = await openEditor(t, [page('v1', 100), page('v2', 105)], {
            confirm: () => assert.fail('Unexpected deletion prompt'),
        });
        const { byId, document, key, requests } = editor;
        const heading = byId('canvas').querySelector('.grouped.selectable');
        heading.focus();
        assert.match(heading.getAttribute('aria-keyshortcuts'), /Shift\+F10/);
        assert.equal(key(heading, 'F10', { shiftKey: true }), false);
        assertGroupedArrangeMenu(document, true);
        assert.equal(document.activeElement.getAttribute('aria-label'), 'Edit text');
        key(document.activeElement, 'Enter');
        const [text] = editor.fields();
        assert.equal(text.value, 'Release heading');
        assert.equal(document.activeElement, text);
        assert.equal(byId('object-actions').disabled, false);
        byId('object-actions').click();
        assertGroupedArrangeMenu(document);
        slideMenuItems(document).get('Delete object').click();
        assert.ok(openSlideMenu(document));
        key(document.activeElement, 'Escape');
        text.focus();
        key(heading, 'Delete');
        assert.deepEqual(requests, [get]);

        const handle = byId('canvas').querySelector('[data-handle="move"]');
        assert.equal(rightClick(handle), false);
        key(document.activeElement, 'Escape');
        assert.equal(document.activeElement, handle);
        assert.equal(rightClick(heading.querySelector('.shape-text')), false);
        assertGroupedArrangeMenu(document, true);
        key(document.activeElement, 'ArrowDown');
        key(document.activeElement, 'Enter');
        const dialog = byId('object-bounds-dialog');
        const fields = [...dialog.querySelectorAll('input:enabled')];
        assert.equal(dialog.open, true);
        assert.equal(document.activeElement, fields[0]);
        assert.deepEqual(fields.map(field => field.name), canResize ? ['x', 'y', 'width', 'height'] : ['x', 'y']);
        assert.ok([...dialog.querySelectorAll('label[hidden] input')].every(field => field.disabled));
        fields[0].value = '105';
        dialog.querySelector('[value="apply"]').click();
        await setImmediate();
        assert.equal(dialog.open, false);
        assert.equal(document.activeElement, byId('canvas').querySelector('.grouped.selectable'));
        assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { shape: 12, x: 105 })]);
    });
}

test('Slides validates and cancels object bounds drafts and undoes precise transforms', async t => {
    const initialWidth = 635013 / 12700;
    const changedWidth = 635014 / 12700;
    const page = (version, width) => {
        const data = identifiedRevision(version, [firstSlide]);
        const slide = data.deck.slides[0];
        Object.assign(slide.shapes[0], { x: 12701 / 12700, y: -12702 / 12700, width, height: 635017 / 12700 });
        slide.shapes[0].paragraphs.unshift({ text: 'Read-only', readOnly: true });
        slide.shapes.push({ ...shape([]), id: 2, drawing: { image: 0 } });
        return data;
    };
    const editor = await openEditor(t, [page('v1', initialWidth), proof(page('v2', changedWidth)), proof(page('v3', initialWidth))], {
        collaboration: true,
    });
    const { byId, document, requests } = editor;
    const [object, picture] = byId('canvas').querySelectorAll('.selectable');
    const dialog = byId('object-bounds-dialog');
    const width = dialog.querySelector('[name="width"]');
    const apply = dialog.querySelector('[value="apply"]');
    assert.deepEqual([...dialog.querySelectorAll('.dialog-actions button')].map(button => button.value), ['cancel', 'apply']);
    assert.equal(dialog.querySelector('button[type="submit"]'), apply);

    const paragraph = object.querySelector('p');
    const range = document.createRange();
    range.selectNodeContents(paragraph);
    document.getSelection().addRange(range);
    assert.equal(rightClick(paragraph), true);
    assert.equal(openSlideMenu(document), undefined);
    document.getSelection().removeAllRanges();

    assert.equal(rightClick(picture), false);
    let items = slideMenuItems(document);
    assert.equal(items.has('Edit text'), false);
    for (const label of ['Size and position', 'Bring to front', 'Delete object']) assert.ok(items.has(label), label);
    items.get('Size and position').click();
    assert.equal(dialog.open, true);
    assert.equal(width.value, '50');
    dialog.querySelector('[value="cancel"]').click();

    function openBounds() {
        assert.equal(rightClick(object), false);
        items = slideMenuItems(document);
        assert.ok(items.has('Edit text'));
        items.get('Size and position').click();
        assert.equal(dialog.open, true);
    }
    function setWidth(value) {
        width.value = value;
        width.dispatchEvent(new document.defaultView.Event('input', { bubbles: true }));
    }
    openBounds();
    assert.deepEqual([...dialog.querySelectorAll('input')].map(field => field.valueAsNumber),
        [1.00008, -1.00016, 50.00102, 50.00134]);
    assert.equal(unloadBlocked(editor), false);
    apply.click();
    assert.equal(dialog.open, false);
    openBounds();
    setWidth('');
    assert.equal(width.validity.valueMissing, true);
    apply.click();
    assert.equal(dialog.open, true);
    setWidth('0');
    apply.click();
    assert.match(dialog.querySelector('.dialog-error').textContent, /positive width and height/);
    setWidth('10000000');
    apply.click();
    assert.match(dialog.querySelector('.dialog-error').textContent, /within the slide editor’s limits/);
    assert.equal(unloadBlocked(editor), true);
    dialog.querySelector('[value="cancel"]').click();
    assert.equal(dialog.open, false);
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(requests, [get]);

    openBounds();
    assert.equal(width.valueAsNumber, 50.00102);
    setWidth(String(changedWidth));
    apply.click();
    await setImmediate();
    assert.equal(dialog.open, false);
    assert.equal(byId('undo').disabled, false);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { shape: 1, width: changedWidth }),
        restore('v2')]);
});

test('Slides reorders by thumbnail drag and keyboard and replays the move by slide ID', async t => {
    const localFirst = [256, 'Local title'];
    const pictures = new Map([[256, 'data:image/png;base64,AQ=='], [257, 'data:image/png;base64,Ag==']]);
    const withPictures = (version, slides) => {
        const data = identifiedRevision(version, slides);
        data.deck.images = [];
        for (const slide of data.deck.slides) {
            const picture = pictures.get(slide.slideId);
            if (!picture) continue;
            const image = data.deck.images.push(picture) - 1;
            slide.shapes.push({ ...shape([]), id: 2, drawing: { image } });
        }
        return data;
    };
    const normal = version => withPictures(version, [localFirst, secondSlide, thirdSlide]);
    const moved = version => withPictures(version, [secondSlide, thirdSlide, localFirst]);
    const editor = await openEditor(t, [withPictures('v1'), normal('v2'), proof(moved('v3')), proof(normal('v4')), proof(moved('v5')),
        withPictures('v6', [secondSlide, localFirst, thirdSlide])], { collaboration: true, observeThumbnails: true });
    const rail = editor.byId('thumbnails');
    const dataTransfer = { setData() {} };
    const drag = (target, type) => {
        const event = new editor.document.defaultView.MouseEvent(type, { bubbles: true, cancelable: true, clientY: 299 });
        Object.defineProperty(event, 'dataTransfer', { value: dataTransfer });
        target.dispatchEvent(event);
    };
    editor.edit(0, localFirst[1]);
    const [first, second, last] = rail.children;
    editor.thumbnailObserver.show(first, true);
    editor.thumbnailObserver.show(second, true);
    const firstPicture = first.querySelector('img');
    const secondPicture = second.querySelector('img');
    const canvasPicture = editor.byId('canvas').querySelector('img');
    const [originalField] = editor.fields();
    last.getBoundingClientRect = () => ({ top: 200, height: 100 });
    drag(first, 'dragstart');
    drag(last, 'dragover');
    assert.equal(last.dataset.drop, 'after');
    drag(last, 'drop');
    await setImmediate();
    assert.equal(editor.byId('position').value, 'Slide 3 of 3');
    assert.deepEqual([...rail.children], [second, last, first]);
    assert.equal(first.querySelector('img'), firstPicture);
    assert.equal(second.querySelector('img'), secondPicture);
    assert.equal(editor.byId('canvas').querySelector('img'), canvasPicture);
    assert.equal(editor.fields()[0], originalField);
    assert.deepEqual(editor.values(), [localFirst[1]]);
    rail.firstElementChild.click();
    editor.byId('undo').click();
    await setImmediate();
    assert.equal(editor.byId('position').value, 'Slide 1 of 3');
    assert.deepEqual([...rail.children], [first, second, last]);
    assert.equal(first.querySelector('img'), firstPicture);
    assert.equal(second.querySelector('img'), secondPicture);
    assert.deepEqual(editor.values(), [localFirst[1]]);
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), [firstSlide[1]]);
    assert.equal(editor.thumbnail(0), firstSlide[1]);
    editor.byId('redo').click();
    const [field] = editor.fields();
    field.click();
    const frame = editor.byId('canvas').querySelector('.object-frame');
    assert.ok(frame);
    field.setSelectionRange(1, 4, 'backward');
    editor.key(field, 'y', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual([...rail.children], [second, last, first]);
    assert.equal(first.querySelector('img'), firstPicture);
    assert.equal(editor.fields()[0], field);
    assert.equal(editor.byId('canvas').querySelector('.object-frame'), frame);
    assert.equal(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd, field.selectionDirection], [1, 4, 'backward']);
    rail.lastElementChild.focus();
    editor.key(rail.lastElementChild, 'ArrowUp', { shiftKey: true });
    await setImmediate();
    assert.equal(editor.byId('position').value, 'Slide 2 of 3');
    assert.equal(rail.children[1], first);
    assert.equal(editor.document.activeElement, first);
    assert.equal(editor.fields()[0], field);
    editor.thumbnailObserver.show(second, false);
    editor.thumbnailObserver.show(second, true);
    assert.equal(second.querySelector('img').src, pictures.get(secondSlide[0]));
    editor.edit(0, 'Edited after reorder');
    assert.equal(editor.thumbnail(1), 'Edited after reorder');
    editor.byId('undo').click();
    assert.equal(editor.thumbnail(1), localFirst[1]);
    assert.deepEqual(editor.requests, [get, post('v1', change(0, localFirst[1])),
        postEdit('v2', 'slideMove', 0, { target: 2 }), restore('v3'), restore('v4'), chained(postEdit('v5', 'slideMove', 2, { target: 1 }))]);
});

test('Slides restores deleted tables without a prompt and retains earlier text history', async t => {
    const initial = identifiedRevision('v1');
    const table = { ...shape([]), id: 8, table: { canEdit: true, columns: [22, 38], rows: [
        { height: 10, cells: [{ column: 0, rowSpan: 1, colSpan: 1, text: 'Row 1' }] },
        { height: 10, cells: [{ column: 0, rowSpan: 1, colSpan: 1, text: 'Row 2' }] },
    ] } };
    initial.deck.slides[0].shapes.push(table);
    const saved = identifiedRevision('v2', [[256, 'Local title'], secondSlide, thirdSlide]);
    saved.deck.slides[0].shapes.push(table);
    const deleted = identifiedRevision('v3', [[256, 'Local title'], secondSlide, thirdSlide]);
    const editor = await openEditor(t, [initial, saved, proof(deleted), proof({ ...saved, version: 'v4' })], {
        collaboration: true, confirm: () => assert.fail('Unexpected deletion prompt'),
    });
    editor.edit(0, 'Local title');
    editor.document.querySelector('#canvas td').click();
    editor.menuAction('object-actions', 'Delete table');
    await setImmediate();
    assert.equal(editor.document.querySelector('#canvas td'), null);
    editor.key(editor.document.body, 'z', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'tableDelete', 0, { shape: 8 }), restore('v3')]);
    assert.equal(editor.document.querySelector('#canvas td').textContent, 'Row 1');
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
});

test('Slides moves and resizes an unambiguous table without first separating the objects', async t => {
    function imported(version, x = 0, width = 22) {
        const data = sizedTable(version, width);
        const slide = data.deck.slides[0];
        slide.slideId = 256;
        slide.shapes[1].x = x;
        Object.assign(slide.shapes[1].table, { textOnly: true, canSeparateObjects: true });
        return data;
    }
    const { byId, requests, key, openTableTools, document } = await openEditor(t,
        [imported('v1'), proof(imported('v2', 1)), proof(imported('v3', 1, 32))]);
    const canvas = byId('canvas');
    canvas.querySelector('td').click();
    const move = canvas.querySelector('[data-handle="move"]');
    move.focus();
    key(move, 'ArrowRight');
    await setImmediate();
    assert.ok(canvas.querySelector('[data-table-axis="column"]'));
    openTableTools();
    const width = byId('table-width');
    assert.ok(!width.disabled && byId('table-text-only').hidden);
    width.value = '32';
    width.dispatchEvent(new document.defaultView.Event('change'));
    await setImmediate();
    const table = { shape: 8, type: 'table', slideId: 256 };
    assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { ...table, x: 1 }),
        chained(postEdit('v2', 'tableColumnWidth', 0, { ...table, column: 0, width: 32 }))]);
});

test('Slides separates an eligible table and shape only on request, and Undo restores the shared ID', async t => {
    function imported(version, locked) {
        const data = sizedTable(version);
        const slide = data.deck.slides[0];
        slide.slideId = 256;
        if (locked) Object.assign(slide.shapes[1].table, { textOnly: true, canSeparateObjects: true });
        else slide.shapes.push({ ...shape(['Footer']), id: 9 });
        return data;
    }
    const { byId, requests, openTableTools } = await openEditor(t,
        [imported('v1', true), proof(imported('v2', false)), proof(imported('v3', true))]);
    const selectTable = () => byId('canvas').querySelector('td').click();
    selectTable();
    openTableTools();
    const action = byId('separate-table-objects');
    assert.ok(!action.hidden && !action.disabled);
    action.click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'separateTableObjects', 0, { slideId: 256, shape: 8 })]);
    selectTable();
    assert.ok(action.hidden);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v2'));
    selectTable();
    assert.equal(action.hidden, false);
});

test('Slides allows cell text selection and editing with locked layout when a table shares an object ID', async t => {
    const data = revision('v1');
    const textTable = {
        ...shape([]), id: 8, table: { canEdit: true, textOnly: true, columns: [22, 38], rows: [
            { height: 18, cells: [
                { column: 0, rowSpan: 1, colSpan: 1, text: 'First' },
                { column: 1, rowSpan: 1, colSpan: 1, text: 'Before' },
            ] },
        ] },
    };
    data.deck.slides[0].shapes.push(textTable);
    const saved = structuredClone(data);
    saved.version = 'v2';
    saved.csrfToken = 'token-v2';
    saved.deck.slides[0].shapes[1].table.rows[0].cells[1].text = 'After';
    const editor = await openEditor(t, [data, saved], { confirm: () => assert.fail('Unexpected deletion prompt') });
    const { byId, document, key, requests } = editor;
    const { MouseEvent, PointerEvent } = document.defaultView;
    const canvas = byId('canvas');
    const box = canvas.querySelector('.text-only-table');
    assert.equal(box.querySelector('[data-table-axis]'), null);
    const [first, second] = box.querySelectorAll('td');
    canvas.getBoundingClientRect = () => ({ width: 100, height: 100 });
    box.focus();
    assert.equal(byId('table-tools-button').disabled, false);
    assert.equal(editor.openTableTools(), true);
    assert.equal(byId('table-tools').hidden, false);
    assert.match(byId('table-text-only').textContent, /shares an object ID/);
    assert.ok(byId('separate-table-objects').hidden);
    assert.equal(byId('table-text-only').hidden, false);
    assert.equal(byId('object-actions').disabled, true);
    assert.equal(canvas.querySelectorAll('.object-handle').length, 0);
    assert.ok([...byId('table-tools').querySelectorAll('[data-table-layout]')].every(control => control.hidden));
    assert.ok([...byId('table-tools').querySelectorAll('[data-table-command]')].every(button => button.disabled));
    assert.equal(editor.tableCommand('rowAfter'), false);
    assert.equal(editor.menuAction('object-actions', 'Delete table'), false);
    for (const [id, value] of [
        ['table-width', '60'], ['table-height', '20'], ['table-fill', '#123456'], ['table-border', '#abcdef'],
    ]) {
        assert.equal(byId(id).disabled, true);
        editor.controlValue(id, value);
    }
    key(box, 'Delete');
    key(box, 'ArrowRight');
    const pointer = (type, x) => box.dispatchEvent(new PointerEvent(type, {
        bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: 10,
    }));
    assert.equal(pointer('pointerdown', 10), true);
    pointer('pointermove', 30);
    pointer('pointerup', 30);
    assert.deepEqual(requests, [get]);

    second.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    assert.equal(document.activeElement, byId('cell-text'));
    assert.equal(byId('cell-text').value, 'Before');
    key(byId('cell-text'), 'Escape');
    first.click();
    editor.openTableTools();
    byId('table-edit-cell').click();
    assert.equal(byId('cell-text').value, 'First');
    key(byId('cell-text'), 'Escape');
    box.focus();
    key(box, 'Enter');
    assert.equal(document.activeElement, first);
    key(first, 'ArrowRight', { shiftKey: true });
    assert.equal(document.activeElement, second);
    assert.equal(byId('table-position').textContent, 'Rows 1 to 1, columns 1 to 2');
    key(second, 'Enter');
    assert.equal(document.activeElement, byId('cell-text'));
    editor.input('cell-text', 'After');
    key(byId('cell-text'), 'Enter');
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 1, text: 'After' })]);
    assert.equal(byId('cell-text'), null);
    const savedCell = canvas.querySelector('.text-only-table [data-cell-selected]');
    assert.equal(savedCell.textContent, 'After');
    assert.equal(document.activeElement, savedCell);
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
    assert.equal(canvas.querySelector('[data-table-axis]'), null);
    assert.equal(cells[0].style.backgroundColor, 'rgb(18, 52, 86)');
    assert.equal(cells[2].dataset.column, '1');
    cells[0].click();
    assert.equal(canvas.querySelectorAll('.object-handle').length, 1);
    assert.equal(editor.tableCommand('fitRow'), false);
    assert.equal(editor.tableCommand('rowAfter'), true);
    assert.equal(openSlideMenu(editor.document), undefined);
    await setImmediate();
    canvas.querySelector('td[data-row="1"]').click();
    editor.openTableTools();
    editor.controlValue('table-height', '25');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableInsertRow', 0, { shape: 8, row: 2 }),
        postEdit('v2', 'tableRowHeight', 0, { shape: 8, row: 1, height: 25 })]);
    assert.equal(editor.byId('table-position').textContent, 'Row 2, column 2');
});

function tableDraftRevision(version, texts) {
    const data = revision(version, texts);
    data.deck.slides[0].shapes.push({
        ...shape([]), id: 8, table: { canEdit: true, columns: [22, 38], rows: [
            { height: 10, cells: [
                { column: 0, rowSpan: 1, colSpan: 1, text: 'First' },
                { column: 1, rowSpan: 1, colSpan: 1, text: 'Second' },
            ] },
        ] },
    });
    return data;
}

function editedCellRevision(version, text) {
    const data = tableDraftRevision(version);
    data.deck.slides[0].shapes[1].table.rows[0].cells[0].text = text;
    return proof(data);
}

test('Slides keeps the double-clicked word selected across formatted cell runs', async t => {
    const data = tableDraftRevision('v1');
    const cell = data.deck.slides[0].shapes[1].table.rows[0].cells[0];
    cell.text = '📊 Total sales';
    cell.textRuns = [{ start: 3, length: 5, bold: true }];
    const { byId, document, key, requests } = await openEditor(t, [data]);
    const td = byId('canvas').querySelector('td');
    const span = td.querySelector('span');
    const range = document.createRange();
    range.selectNodeContents(span);
    document.getSelection().addRange(range);
    span.dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    const field = byId('cell-text');
    assert.equal(field.value.slice(field.selectionStart, field.selectionEnd), 'Total');
    key(field, 'Escape');
    assert.equal(td.querySelector('span'), span);
    assert.equal(td.firstElementChild.hidden, false);
    assert.deepEqual(requests, [get]);
});

test('Slides edits table text inline, leaves composition and Shift+Enter native and restores the cell on undo', async t => {
    const text = '📊\n合計';
    const editor = await openEditor(t, [tableDraftRevision('v1'), editedCellRevision('v2', text),
        editedCellRevision('v3', 'First'), editedCellRevision('v4', text)]);
    const { byId, key, document, requests } = editor;
    const canvas = byId('canvas');
    const stage = canvas.parentElement;
    const cell = () => canvas.querySelector('td');
    cell().click();
    stage.scrollLeft = 59;
    stage.scrollTop = 42;
    assert.equal(key(cell(), 'F2'), false);
    const field = byId('cell-text');
    assert.equal(document.activeElement, field);
    assert.equal(field.maxLength, 32767);
    assert.equal(field.style.fontSize, cell().firstElementChild.style.fontSize);
    assert.equal(field.selectionStart, 5);
    assert.equal(cell().firstElementChild.hidden, true);
    assert.equal(canvas.querySelectorAll('.object-handle').length, 1);
    field.click();
    assert.equal(document.activeElement, field);
    assert.equal(key(field, 'Enter', { shiftKey: true }), true);
    field.dispatchEvent(new document.defaultView.CompositionEvent('compositionstart', { bubbles: true }));
    editor.input('cell-text', text);
    assert.equal(unloadBlocked(editor), true);
    assert.equal(key(field, 'Enter'), true);
    assert.equal(key(field, 'Escape', { isComposing: true }), true);
    field.dispatchEvent(new document.defaultView.CompositionEvent('compositionend', { bubbles: true }));
    assert.equal(key(field, 'z', { ctrlKey: true }), true);
    assert.deepEqual(requests, [get]);
    assert.equal(key(field, 'Enter'), false);
    await setImmediate();
    assert.equal(byId('cell-text'), null);
    assert.equal(unloadBlocked(editor), false);
    assert.equal(cell().textContent, text);
    assert.equal(document.activeElement, cell());
    assert.match(editor.thumbnail(0), /合計/);
    assert.deepEqual([stage.scrollLeft, stage.scrollTop], [59, 42]);
    key(cell(), 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(cell().textContent, 'First');
    assert.equal(document.activeElement, cell());
    byId('redo').click();
    await setImmediate();
    assert.equal(cell().textContent, text);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text }),
        restore('v2'), restore('v3')]);
});

test('Slides replaces cell text by typing and commits the original cell while selection changes', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [tableDraftRevision('v1'), () => pending.promise]);
    const { byId, key, document, requests } = editor;
    const canvas = byId('canvas');
    const [first, second] = canvas.querySelectorAll('td');
    first.click();
    assert.equal(key(first, 'x', { ctrlKey: true }), true);
    assert.equal(key(first, 'x', { isComposing: true }), true);
    assert.equal(byId('cell-text'), null);
    assert.equal(key(first, '📊'), false);
    const field = byId('cell-text');
    assert.equal(field.value, '📊');
    assert.equal(field.selectionStart, 2);
    assert.equal(byId('save').disabled, false);
    assert.equal(unloadBlocked(editor), true);
    second.click();
    await setImmediate();
    assert.equal(field.readOnly, true);
    assert.equal(document.activeElement, second);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text: '📊' })]);
    pending.resolve(Response.json(editedCellRevision('v2', '📊')));
    await setImmediate();
    assert.equal(canvas.querySelector('td').textContent, '📊');
    assert.equal(document.activeElement, canvas.querySelector('td[data-column="1"]'));
    assert.equal(byId('table-position').textContent, 'Row 1, column 2');
    assert.equal(byId('cell-text'), null);
    assert.equal(unloadBlocked(editor), false);
    first.dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    assert.equal(byId('cell-text'), null);
});

test('Slides waits for composition to finish on cell blur and saves the original slide during navigation', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [tableDraftRevision('v1'), () => pending.promise]);
    const { byId, key, document, requests } = editor;
    const first = byId('canvas').querySelector('td');
    first.click();
    key(first, 'Enter');
    const field = byId('cell-text');
    const { CompositionEvent } = document.defaultView;
    field.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
    editor.input('cell-text', 'Pending');
    byId('next').focus();
    await setImmediate();
    assert.deepEqual(requests, [get]);
    field.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }));
    editor.input('cell-text', '確定');
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text: '確定' })]);
    byId('next').click();
    assert.equal(byId('position').value, 'Slide 2 of 2');
    pending.resolve(Response.json(editedCellRevision('v2', '確定')));
    await setImmediate();
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.equal(unloadBlocked(editor), false);
    byId('previous').click();
    assert.equal(byId('canvas').querySelector('td').textContent, '確定');
    assert.equal(byId('cell-text'), null);
});

test('Slides holds a peer update while editing a cell and never sends the stale command', async t => {
    const peer = text => ({ ...tableDraftRevision(text), presenceScope: 'presence-deck' });
    const editor = await openEditor(t, [peer('v1'), peer('v2')], { collaboration: true });
    const { byId, key, requests } = editor;
    const first = byId('canvas').querySelector('td');
    first.click();
    key(first, 'Enter');
    editor.input('cell-text', 'Keep this');
    await editor.advance(5000, 'v2');
    key(byId('cell-text'), 'Enter');
    await setImmediate();
    assert.deepEqual(requests, [get]);
    assert.equal(byId('cell-text').value, 'Keep this');
    assert.match(byId('message').textContent, /presentation changed/i);
    key(byId('cell-text'), 'Escape');
    await editor.advance(5000);
    assert.deepEqual(requests, [get, get]);
    assert.equal(editor.snapshot().version, 'v2');
});

test('Slides retains the cell draft when a save response has different text', async t => {
    const editor = await openEditor(t, [tableDraftRevision('v1'), editedCellRevision('v2', 'Other')]);
    const { byId, key, requests } = editor;
    const cell = byId('canvas').querySelector('td');
    cell.click();
    key(cell, 'x');
    key(byId('cell-text'), 'Enter');
    await setImmediate();
    assert.equal(byId('cell-text').value, 'x');
    assert.equal(byId('cell-text').readOnly, true);
    assert.match(byId('message').textContent, /saved table cell did not match/i);
    assert.equal(unloadBlocked(editor), true);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text: 'x' })]);
});

test('Slides tabs across merged anchors in both directions and keeps editing after a save', async t => {
    function merged(version, text) {
        const data = sizedTable(version);
        const rows = data.deck.slides[0].shapes[1].table.rows;
        rows[0].cells[0].rowSpan = 2;
        rows[0].cells[1].text = text;
        rows[1].cells.shift();
        return data;
    }
    const editor = await openEditor(t, [merged('v1', 'Second'), proof(merged('v2', 'Saved'))]);
    const { byId, key, document, requests } = editor;
    const cells = () => byId('canvas').querySelectorAll('td');
    cells()[0].click();
    assert.equal(key(cells()[0], 'Tab', { shiftKey: true }), true);
    key(cells()[0], 'Tab');
    assert.equal(document.activeElement, cells()[1]);
    key(cells()[1], 'Enter');
    editor.input('cell-text', 'Saved');
    key(byId('cell-text'), 'Tab');
    await setImmediate();
    assert.equal(byId('cell-text').parentElement, cells()[2]);
    assert.equal(byId('cell-text').value, 'Last');
    assert.equal(byId('cell-text').selectionStart, 0);
    assert.equal(byId('cell-text').selectionEnd, 4);
    assert.equal(key(byId('cell-text'), 'Tab'), true);
    key(byId('cell-text'), 'Tab', { shiftKey: true });
    assert.equal(byId('cell-text').parentElement, cells()[1]);
    key(byId('cell-text'), 'Tab', { shiftKey: true });
    assert.equal(byId('cell-text').parentElement, cells()[0]);
    key(byId('cell-text'), 'Escape');
    assert.equal(document.activeElement, cells()[0]);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 1, text: 'Saved' })]);
});

test('Slides keeps a failed cell save available for correction and explicit retry', async t => {
    const editor = await openEditor(t, [tableDraftRevision('v1'),
        Response.json({ error: 'Rejected' }, { status: 422 }), editedCellRevision('v2', 'Corrected')]);
    const { byId, key, requests } = editor;
    const first = byId('canvas').querySelector('td');
    first.click();
    key(first, 'Enter');
    const field = byId('cell-text');
    editor.input('cell-text', 'Rejected');
    key(field, 's', { ctrlKey: true });
    await setImmediate();
    assert.equal(field.readOnly, false);
    assert.equal(unloadBlocked(editor), true);
    field.blur();
    await setImmediate();
    assert.equal(requests.length, 2);
    field.focus();
    editor.input('cell-text', 'Corrected');
    byId('save').click();
    await setImmediate();
    assert.equal(byId('cell-text'), null);
    assert.equal(unloadBlocked(editor), false);
    assert.equal(byId('canvas').querySelector('td').textContent, 'Corrected');
    assert.deepEqual(requests, [get, ...['Rejected', 'Corrected'].map(text =>
        postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text }))]);
});

test('Slides formats selected table cells after saving text and retains selection through Undo and Redo', async t => {
    const texts = ['Local title', 'Detail', 'Footer', 'Another slide'];
    const table = (version, bold) => {
        const data = tableDraftRevision(version, texts);
        const table = data.deck.slides[0].shapes[1].table;
        table.textOnly = true;
        for (const cell of table.rows[0].cells) cell.format = { bold };
        return data;
    };
    const initial = table('v1', false);
    initial.deck.slides[0].shapes[0].paragraphs[0].text = 'Title';
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [initial, () => pending.promise, proof(table('v3', true)),
        proof(table('v4', false)), proof(table('v5', true)), proof(table('v6', false))]);
    const { byId, document, key, requests } = editor;
    editor.edit(0, texts[0]);
    const canvas = byId('canvas');
    const [first, second] = canvas.querySelectorAll('td');
    second.click();
    key(second, 'ArrowLeft', { shiftKey: true });
    assert.ok(slideCommands(document).suggested.includes('bold'));
    assert.equal(byId('bullets').disabled, true);
    assert.equal(byId('table-fill').disabled, true);
    assert.equal(key(first, 'b', { ctrlKey: true }), false);
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', change(0, texts[0]))]);
    assert.equal(byId('bold').disabled, true);
    pending.resolve(Response.json(table('v2', false)));
    await setImmediate();
    assert.deepEqual(requests.at(-1), postEdit('v2', 'tableTextFormat', 0,
        { shape: 8, row: 0, column: 0, rows: 1, columns: 2, tableFormat: { bold: true } }));
    for (const [command, pressed] of [[null, true], ['undo', false], ['redo', true], ['undo', false]]) {
        if (command) byId(command).click();
        await setImmediate();
        assert.equal(byId('bold').getAttribute('aria-pressed'), String(pressed));
        assert.equal(document.activeElement, canvas.querySelector('td'));
        assert.equal(canvas.querySelectorAll('[data-cell-selected]').length, 2);
        assert.equal(editor.values()[0], texts[0]);
    }
    assert.deepEqual(requests.slice(3), [restore('v3'), restore('v4'), restore('v5')]);
    byId('undo').click();
    assert.equal(editor.values()[0], 'Title');
    assert.equal(byId('bullets').disabled, false);
});

test('Slides applies each text control to the active cell and returns keyboard focus there', async t => {
    const changes = [{ bold: false }, { italic: true }, { underline: true }, { strike: true },
        { fontFamily: 'Arial' }, { fontSize: 18.25 }, { color: '#ABCDEF' }, { align: 'right' }];
    const initial = { bold: true, fontFamily: 'Imported font', fontSize: 11, color: '#203040', align: 'center' };
    const revisions = Array.from({ length: changes.length + 1 }, (_, index) => {
        const data = tableDraftRevision('v' + (index + 1));
        const cell = data.deck.slides[0].shapes[1].table.rows[0].cells[1];
        cell.format = Object.assign({}, initial, ...changes.slice(0, index));
        cell.textRuns = [{ start: 0, length: cell.text.length, bold: cell.format.bold, color: cell.format.color }];
        return data;
    });
    const editor = await openEditor(t, revisions);
    const { byId, key, document, requests } = editor;
    const cell = () => byId('canvas').querySelector('[data-column="1"]');
    cell().click();
    assert.equal(byId('bold').getAttribute('aria-pressed'), 'true');
    assert.equal(byId('font-family').value, initial.fontFamily);
    assert.equal(byId('text-color').value, initial.color);
    assert.equal(document.querySelector('[data-align="center"]').getAttribute('aria-pressed'), 'true');
    const size = byId('font-size');
    size.focus();
    editor.input('font-size', '20');
    key(size, 'Escape');
    assert.equal(size.value, '11');
    assert.equal(document.activeElement, cell());
    const actions = [
        () => byId('bold').click(),
        () => key(cell(), 'i', { metaKey: true }),
        () => key(cell(), 'u', { ctrlKey: true }),
        () => byId('strike').click(),
        () => editor.controlValue('font-family', 'Arial'),
        () => { size.focus(); editor.input('font-size', '18.25'); key(size, 'Enter'); },
        () => editor.controlValue('text-color', '#abcdef'),
        () => document.querySelector('[data-align="right"]').click(),
    ];
    for (const [i, action] of actions.entries()) {
        action();
        await setImmediate();
        assert.deepEqual(requests[i + 1], postEdit('v' + (i + 1), 'tableTextFormat', 0,
            { shape: 8, row: 0, column: 1, tableFormat: changes[i] }));
        assert.equal(document.activeElement, cell());
        assert.equal(byId('cell-text'), null);
    }
    assert.equal(unloadBlocked(editor), false);
    assert.equal(requests.length, actions.length + 1);
    for (const root of [byId('canvas'), byId('thumbnails')]) {
        const text = root.querySelectorAll('td')[1].firstChild;
        assert.equal(text.style.textAlign, 'right');
        assert.equal(text.style.fontSize, '18.25cqw');
        assert.equal(text.style.fontStyle, 'italic');
        assert.match(text.style.fontFamily, /Arial/);
        assert.equal(text.firstChild.style.textDecoration, 'underline line-through');
        assert.equal(text.firstChild.style.color, 'rgb(171, 205, 239)');
    }
    key(cell(), 'Escape');
    assert.equal(byId('bold').disabled, true);
});

test('Slides blocks unsafe table formatting and protects unsaved cell text', async t => {
    const data = tableDraftRevision('v1');
    data.deck.slides[0].shapes[1].table.rows[0].cells[0].formatReadOnly = true;
    const editor = await openEditor(t, [data]);
    const { byId, key, document, requests } = editor;
    const [first, second] = byId('canvas').querySelectorAll('td');
    first.click();
    assert.equal(byId('bold').disabled, true);
    assert.match(slideCommands(document).reason(byId('bold')), /read-only/);
    key(first, 'ArrowRight', { shiftKey: true });
    assert.equal(byId('font-family').disabled, true);
    assert.equal(key(second, 'i', { metaKey: true }), true);
    second.click();
    assert.equal(byId('bold').disabled, false);
    key(second, 'Enter');
    editor.input('cell-text', 'Unsent text');
    byId('bold').click();
    assert.equal(byId('cell-text').parentElement, second);
    assert.equal(byId('cell-text').value, 'Unsent text');
    assert.equal(document.activeElement, byId('cell-text'));
    assert.deepEqual(requests, [get]);
});

function sizedTable(version, width = 22, height = 10) {
    const data = tableDraftRevision(version);
    const shape = data.deck.slides[0].shapes[1];
    shape.table.columns[0] = width;
    shape.table.rows[0].height = height;
    shape.table.rows.push({ height: 15, cells: [
        { column: 0, colSpan: 1, rowSpan: 1, text: 'Longest entry' },
        { column: 1, colSpan: 1, rowSpan: 1, text: 'Last' },
    ] });
    shape.width = width + 38;
    shape.height = height + 15;
    return data;
}

test('Slides drags only interior table separators at canvas zoom and cancels without saving', async t => {
    const editor = await openEditor(t, [sizedTable('v1'), sizedTable('v2', 30), sizedTable('v3', 30, 1)]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const { PointerEvent } = editor.document.defaultView;
    const pointer = (line, type, clientX = 0, clientY = 0) => line.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true,
    }));
    assert.equal(canvas.querySelectorAll('[data-table-axis]').length, 2);
    assert.equal(editor.byId('thumbnails').querySelector('[data-table-axis]'), null);
    const column = canvas.querySelector('[data-table-axis="column"]');
    canvas.querySelector('td[data-column="1"][data-row="1"]').click();
    for (const cancel of ['Escape', 'pointercancel', 'lostpointercapture']) {
        pointer(column, 'pointerdown');
        pointer(column, 'pointermove', 16);
        assert.equal(column.style.transform, 'translateX(16px)');
        if (cancel === 'Escape') editor.key(editor.document.activeElement, cancel);
        else pointer(column, cancel);
        assert.equal(column.style.transform, '');
        pointer(column, 'pointerup', 16);
    }
    pointer(column, 'pointerdown');
    pointer(column, 'pointerup', 2, 12);
    assert.deepEqual(editor.requests, [get]);
    pointer(column, 'pointerdown');
    pointer(column, 'pointerup', 16, 5);
    await setImmediate();
    assert.equal(editor.byId('table-position').textContent, 'Row 2, column 2');
    const row = canvas.querySelector('[data-table-axis="row"]');
    pointer(row, 'pointerdown');
    pointer(row, 'pointerup', 10, -70);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 8, column: 0, width: 30 }),
        postEdit('v2', 'tableRowHeight', 0, { shape: 8, row: 0, height: 1 })]);
});

test('Slides AutoFits rendered table content across the whole axis, saves once and supports undo', async t => {
    const editor = await openEditor(t, [sizedTable('v1'), proof(sizedTable('v2', 33)), proof(sizedTable('v3')),
        proof(sizedTable('v4', 22, 16))]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const { MouseEvent } = editor.document.defaultView;
    function fit(axis, dimension, extents) {
        const cells = canvas.querySelectorAll(`td[data-${axis}="0"] > div`);
        cells.forEach((text, i) => {
            text.parentElement.style.border = '1px solid';
            text.getBoundingClientRect = () => ({ [dimension]: text.style[dimension] === 'max-content' ? extents[i] : 0 });
        });
        canvas.querySelector(`[data-table-axis="${axis}"]`).dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
        assert.ok([...cells].every(text => !text.style[dimension]));
        assert.equal(editor.byId('cell-text'), null);
    }
    fit('column', 'width', [17, 63.5]);
    await setImmediate();
    editor.byId('undo').click();
    await setImmediate();
    fit('row', 'height', [12, 30]);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 8, column: 0, width: 33 }),
        restore('v2'), chained(postEdit('v3', 'tableRowHeight', 0, { shape: 8, row: 0, height: 16 }))]);
    canvas.querySelector('td').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    assert.equal(editor.byId('cell-text').parentElement, canvas.querySelector('td'));
});

test('Slides retains the original and proposed table sizes after an AutoFit conflict', async t => {
    const editor = await openEditor(t, [sizedTable('v1'), conflict()]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 100, height: 100 });
    canvas.querySelector('td > div').getBoundingClientRect = () => ({ width: 36 });
    const fit = () => canvas.querySelector('[data-table-axis="column"]').dispatchEvent(
        new editor.document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    fit();
    await setImmediate();
    fit();
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local, original] = editor.byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /column 1\nwidth: 36/);
    assert.match(original.value, /Width: 22 pt/);
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 8, column: 0, width: 36 })]);
});

test('Slides keeps AutoFit available for the last column and hides separators on transformed tables', async t => {
    const data = sizedTable('v1');
    const shapes = data.deck.slides[0].shapes;
    for (const extra of [{ groupPath: [7], groupMatrix: { a: 2, b: 0, c: 0, d: 2 } },
        { drawing: { rotation: 45 } }, { drawing: { flipVertical: true } }]) {
        shapes.push({ ...shapes[1], id: 8 + shapes.length, ...extra });
    }
    const saved = structuredClone(data);
    saved.version = 'v2';
    saved.deck.slides[0].shapes[1].table.columns[1] = 45;
    const editor = await openEditor(t, [data, saved]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 100, height: 100 });
    assert.equal(canvas.querySelectorAll('[data-table-axis]').length, 2);
    canvas.querySelector('td[data-column="1"]').click();
    canvas.querySelector('td[data-column="1"] > div').getBoundingClientRect = () => ({ width: 45 });
    assert.equal(editor.tableCommand('fitColumn'), true);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 8, column: 1, width: 45 })]);
});

test('Slides enables direct merge and split for the selected cells and keeps the table panel open', async t => {
    const merged = tableDraftRevision('v2');
    const cells = merged.deck.slides[0].shapes[1].table.rows[0].cells;
    cells[0].colSpan = 2;
    cells.pop();
    const editor = await openEditor(t, [tableDraftRevision('v1'), merged, tableDraftRevision('v3')]);
    const { byId, document, key, requests } = editor;
    const canvas = byId('canvas');
    const first = canvas.querySelector('td');
    first.click();
    assert.equal(editor.tableCommand('tableMerge'), false);
    assert.equal(editor.tableCommand('tableDeleteRow'), false);
    rightClick(first);
    const menu = slideMenuItems(document);
    assert.equal(isMenuItemDisabled(menu.get('Merge selected cells')), true);
    assert.match(menu.get('Delete row').title, /at least one row/);
    key(document.activeElement, 'Escape');

    key(first, 'ArrowRight', { shiftKey: true });
    assert.equal(editor.tableCommand('tableMerge'), true);
    await setImmediate();
    assert.equal(byId('table-tools').hidden, false);
    assert.equal(canvas.querySelector('td[data-cell-selected]').colSpan, 2);
    assert.equal(editor.tableCommand('tableMerge'), false);
    assert.equal(editor.tableCommand('tableSplit'), true);
    await setImmediate();
    assert.equal(editor.tableCommand('tableSplit'), false);
    assert.equal(openSlideMenu(document), undefined);
    assert.deepEqual(requests, [get,
        postEdit('v1', 'tableMerge', 0, { shape: 8, row: 0, column: 0, rows: 1, columns: 2 }),
        postEdit('v2', 'tableSplit', 0, { shape: 8, row: 0, column: 0 }),
    ]);
});

test('Slides drafts preserve a focused table width through autosave and commit it to the selected cell', async t => {
    const pending = Promise.withResolvers();
    const texts = ['Autosaved title', 'Detail', 'Footer', 'Another slide'];
    const saved = tableDraftRevision('v3', texts);
    saved.deck.slides[0].shapes[1].table.columns[1] = 45;
    const editor = await openEditor(t, [tableDraftRevision('v1'), () => pending.promise, saved], { collaboration: true });
    const { byId, document, key, requests } = editor;
    editor.edit(0, texts[0]);
    await editor.advance(1500);
    assert.deepEqual(requests, [get, post('v1', change(0, texts[0]))]);

    byId('canvas').querySelectorAll('td')[1].click();
    const width = byId('table-width');
    width.focus();
    editor.input('table-width', '45');
    pending.resolve(Response.json(tableDraftRevision('v2', texts)));
    await setImmediate();
    assert.equal(document.activeElement, width);
    assert.equal(width.value, '45');
    assert.equal(unloadBlocked(editor), true);
    assert.equal(byId('save-status').textContent, 'Draft');
    editor.controlValue('table-width', width.value);
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', change(0, texts[0])),
        postEdit('v2', 'tableColumnWidth', 0, { shape: 8, column: 1, width: 45 })]);
    assert.equal(unloadBlocked(editor), false);
    assert.equal(byId('save-status').textContent, 'Saved');

    const height = byId('table-height');
    height.focus();
    editor.input('table-height', '20');
    key(height, 'Escape');
    assert.equal(height.value, '10');
    assert.equal(unloadBlocked(editor), false);
    editor.input('table-height', '25');
    byId('canvas').querySelector('td').click();
    assert.equal(height.value, '10');
    assert.equal(width.value, '22');
    assert.equal(unloadBlocked(editor), false);
    editor.controlValue('table-height', height.value);
    assert.equal(requests.length, 3);
});

test('Slides drafts delay a peer refresh until the row height draft is discarded', async t => {
    const pending = Promise.withResolvers();
    const initial = { ...tableDraftRevision('v1'), presenceScope: 'presence-deck' };
    const remote = { ...tableDraftRevision('v2'), presenceScope: 'presence-deck' };
    remote.deck.slides[0].shapes[1].table.rows[0].height = 30;
    const editor = await openEditor(t, [initial, () => pending.promise, remote], { collaboration: true });
    const { byId, document, key, requests } = editor;
    byId('canvas').querySelector('td').click();
    await editor.advance(5000, 'v2');
    assert.deepEqual(requests, [get, get]);
    const height = byId('table-height');
    height.focus();
    editor.input('table-height', '25');
    pending.resolve(Response.json(remote));
    await setImmediate();
    assert.equal(editor.snapshot().version, 'v1');
    assert.equal(document.activeElement, height);
    assert.equal(height.value, '25');
    assert.equal(unloadBlocked(editor), true);

    key(height, 'Escape');
    assert.equal(unloadBlocked(editor), false);
    await editor.advance(5000);
    assert.equal(editor.snapshot().version, 'v2');
    assert.equal(height.value, '30');
    assert.deepEqual(requests, [get, get, get]);
});

test('Slides drafts warn for modified cell and authoring forms and keep a conflicted cell selectable', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [tableDraftRevision('v1'), () => pending.promise]);
    const { byId, document, requests } = editor;
    editor.fields()[0].focus();
    byId('font-size').focus();
    editor.input('font-size', '20');
    assert.equal(unloadBlocked(editor), true);
    editor.key(byId('font-size'), 'Escape');
    assert.equal(unloadBlocked(editor), false);

    for (const [open, name, field, initial, edit] of [
        [() => editor.menuAction('insert-shape', 'Customize shape…'), 'shape-dialog', 'shape-text', '', 'Shape draft'],
        [() => byId('insert-table').click(), 'table-dialog', 'table-rows', '3', '4'],
    ]) {
        open();
        const dialog = byId(name);
        assert.equal(unloadBlocked(editor), false);
        editor.input(field, edit);
        assert.equal(unloadBlocked(editor), true);
        editor.input(field, initial);
        assert.equal(unloadBlocked(editor), false);
        editor.input(field, edit);
        dialog.querySelector('[value="cancel"]').click();
        assert.equal(unloadBlocked(editor), false);
        assert.equal(byId(field).value, initial);
    }

    byId('canvas').querySelector('td').click();
    editor.openTableTools();
    byId('table-edit-cell').click();
    assert.equal(unloadBlocked(editor), false);
    editor.input('cell-text', 'Unsent cell');
    assert.equal(unloadBlocked(editor), true);
    const field = byId('cell-text');
    editor.key(field, 'Enter');
    assert.equal(field.readOnly, true);
    byId('next').click();
    editor.key(field, 'Escape');
    assert.equal(byId('cell-text'), field);
    pending.resolve(conflict());
    await setImmediate();
    assert.equal(field.readOnly, true);
    assert.equal(field.disabled, false);
    assert.equal(field.value, 'Unsent cell');
    assert.equal(byId('save').disabled, true);
    document.querySelector('.editor-recovery-action button').click();
    const recovery = byId('editor-recovery');
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /text: Unsent cell/);
    assert.match(original.value, /Text: First/);
    recovery.close();
    editor.key(field, 'Escape');
    assert.equal(unloadBlocked(editor), false);
    document.querySelector('.editor-recovery-action button').click();
    assert.match(local.value, /text: Unsent cell/);
    assert.match(original.value, /Text: First/);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, {
        shape: 8, row: 0, column: 0, text: 'Unsent cell',
    })]);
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
    assert.equal(rightClick(cell), false);
    const items = slideMenuItems(editor.document);
    assert.ok(items.has('Edit cell'));
    assert.ok(items.has('Insert row above'));
    for (const label of ['Edit text', 'Size and position', 'Delete table', 'Bring to front']) assert.equal(items.has(label), false);
    editor.key(editor.document.activeElement, 'Escape');
    cell.click();
    assert.equal(editor.byId('table-tools-button').disabled, false);
    assert.equal(editor.openTableTools(), true);
    assert.equal(editor.byId('table-tools').hidden, false);
    assert.equal(editor.byId('object-actions').disabled, true);
    assert.match(editor.byId('object-actions').title, /Table tools.*grouped table/);
    assert.equal(canvas.querySelectorAll('.object-handle').length, 0);
    editor.controlValue('table-width', '60');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 12, column: 0, width: 60 })]);
    assert.equal(editor.byId('table-position').textContent, 'Row 1, column 1');
    assert.equal(canvas.querySelector('td[data-cell-selected]').dataset.row, '0');
});

test('Slides displays table run typography and native paragraph alignments separately from toolbar state', async t => {
    const data = tableDraftRevision('v1');
    const [cell] = data.deck.slides[0].shapes[1].table.rows[0].cells;
    Object.assign(cell, {
        text: 'First\nline\n\nLast', textColor: '#112233', bold: true,
        format: { bold: false, color: '#AABBCC', fontFamily: 'Georgia', fontSize: 20,
            italic: true, underline: true, align: 'center' },
        textRuns: [{ start: 0, length: 5, bold: false, color: '#AABBCC' },
            { start: 12, length: 4, format: { fontFamily: 'Arial', fontSize: 14, strike: true } }],
        paragraphs: [{ start: 0, length: 10, align: 'center' }, { start: 11, length: 0, align: 'left' },
            { start: 12, length: 4, align: 'right' }],
    });
    const { byId, document } = await openEditor(t, [data]);
    byId('canvas').querySelector('td').click();
    assert.equal(byId('bold').getAttribute('aria-pressed'), 'false');
    assert.equal(byId('italic').getAttribute('aria-pressed'), 'true');
    assert.equal(byId('text-color').value, '#aabbcc');
    assert.equal(document.querySelector('[data-align="center"]').getAttribute('aria-pressed'), 'true');
    byId('present').click();
    assert.equal(byId('bold').disabled, true);
    for (const root of [byId('canvas'), byId('thumbnails')]) {
        const text = root.querySelector('td > div');
        assert.equal(text.textContent, cell.text);
        assert.equal(text.style.color, 'rgb(17, 34, 51)');
        assert.equal(text.style.fontWeight, '700');
        assert.deepEqual([...text.children].map(p => p.style.textAlign), ['center', 'left', 'right']);
        const [first, rest, last] = text.querySelectorAll('span');
        assert.equal(first.style.color, 'rgb(170, 187, 204)');
        assert.equal(first.style.fontWeight, '400');
        assert.equal(first.style.textDecoration, 'underline');
        assert.equal(rest.textContent, '\nline');
        assert.equal(rest.style.fontWeight, '700');
        assert.equal(last.style.textDecoration, 'line-through');
        assert.match(last.style.fontFamily, /Arial/);
        assert.equal(last.style.fontSize, '14cqw');
        assert.equal(last.style.fontStyle, 'normal');
    }
});

test('Slides expands a selection through a merged cell for clipboard and fill', async t => {
    const data = sizedTable('v1');
    const table = data.deck.slides[0].shapes[1].table;
    table.columns.push(20);
    for (const row of table.rows) row.cells.push({ column: 2, rowSpan: 1, colSpan: 1, text: 'End' });
    table.rows[0].cells[0].colSpan = 2;
    table.rows[0].cells.splice(1, 1);
    const updated = structuredClone(data);
    updated.version = 'v2';
    const { byId, requests } = await openEditor(t, [data, updated]);
    const canvas = byId('canvas');
    canvas.querySelector('[data-row="1"][data-column="1"]').click();
    objectClick(canvas.querySelector('[data-row="0"][data-column="2"]'), { shiftKey: true });
    assert.equal(canvas.querySelectorAll('td[data-cell-selected]').length, 5);
    const clipboard = objectClipboard();
    assert.equal(clipboard.dispatch(canvas.querySelector('[data-row="0"][data-column="2"]'), 'copy'), false);
    assert.equal(clipboard.entries.get('text/plain'), 'First\t\tEnd\nLongest entry\tLast\tEnd');
    assert.match(clipboard.entries.get('text/html'), /colspan="2"/);
    const fill = byId('table-fill-home');
    assert.equal(fill.disabled, false);
    fill.focus();
    fill.click();
    byId('editor-color-palette').querySelector('[data-color="#107349"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'tableFill', 0,
        { shape: 8, row: 0, column: 0, rows: 2, columns: 3, color: '#107349' })]);
    assert.equal(canvas.querySelectorAll('td[data-cell-selected]').length, 5);
    assert.equal(canvas.ownerDocument.activeElement, canvas.querySelector('[data-row="0"][data-column="2"]'));
});

test('Slides copies the pending hex fill and queues keyboard Undo and button Redo in proof order', async t => {
    function table(version, fill) {
        const data = sizedTable(version);
        const slide = data.deck.slides[0];
        slide.slideId = 256;
        const table = slide.shapes[1].table;
        table.canCopy = true;
        for (const { cells } of table.rows) for (const cell of cells) cell.fill = fill;
        return proof(data);
    }

    const fillSave = Promise.withResolvers();
    const undoSave = Promise.withResolvers();
    const { byId, document, key, requests } = await openEditor(t, [table('v1', '#112233'), () => fillSave.promise,
        () => undoSave.promise, table('v4', '#A1B2C3')]);
    const canvas = byId('canvas');
    const first = canvas.querySelector('td');
    first.click();
    key(first, 'a', { ctrlKey: true });
    const clipboard = objectClipboard();
    assert.equal(clipboard.dispatch(document.activeElement, 'copy'), false);
    assert.ok(clipboard.entries.has('application/x-cellbridge-slide-object'));
    clipboard.entries.clear();

    const fill = byId('table-fill-home');
    fill.focus();
    fill.click();
    const hex = byId('editor-color-palette').querySelector('[aria-label="Hex color"]');
    hex.value = '#a1b2c3';
    key(hex, 'Enter');
    assert.equal(document.activeElement, canvas.querySelector('td[data-cell-selected]:focus'));
    await setImmediate();
    const fillRequest = chained(postEdit('v1', 'tableFill', 0,
        { shape: 8, row: 0, column: 0, rows: 2, columns: 2, color: '#A1B2C3' }));
    assert.deepEqual(requests, [get, fillRequest]);

    assert.equal(clipboard.dispatch(document.activeElement, 'copy'), false);
    assert.equal(clipboard.entries.get('text/plain'), 'First\tSecond\nLongest entry\tLast');
    assert.equal(clipboard.entries.has('application/x-cellbridge-slide-object'), false);
    const html = document.createElement('template');
    html.innerHTML = clipboard.entries.get('text/html');
    assert.deepEqual([...html.content.querySelectorAll('td')].map(cell => cell.style.backgroundColor),
        Array(4).fill('rgb(161, 178, 195)'));
    assert.equal(first.style.backgroundColor, 'rgb(17, 34, 51)');

    assert.equal(byId('undo').disabled, false);
    assert.equal(key(document.activeElement, 'z', { ctrlKey: true }), false);
    assert.equal(byId('redo').disabled, false);
    byId('redo').click();
    assert.deepEqual(requests, [get, fillRequest]);
    fillSave.resolve(Response.json(table('v2', '#A1B2C3')));
    await setImmediate();
    assert.deepEqual(requests, [get, fillRequest, restore('v2')]);
    assert.equal(canvas.querySelector('td').style.backgroundColor, 'rgb(161, 178, 195)');

    undoSave.resolve(Response.json(table('v3', '#112233')));
    await setImmediate();
    assert.deepEqual(requests, [get, fillRequest, restore('v2'), restore('v3')]);
    assert.equal(canvas.querySelector('td').style.backgroundColor, 'rgb(161, 178, 195)');
});

test('Slides copies the requested fill only inside the pending range from Table tools', async t => {
    const pending = Promise.withResolvers();
    const data = tableDraftRevision('v1');
    const saved = structuredClone(data);
    Object.assign(saved, { version: 'v2', csrfToken: 'token-v2' });
    saved.deck.slides[0].shapes[1].table.rows[0].cells[0].fill = '#A1B2C3';
    const editor = await openEditor(t, [data, () => pending.promise]);
    const { byId, document, key } = editor;
    const canvas = byId('canvas');
    const first = canvas.querySelector('td');
    first.click();
    assert.equal(editor.openTableTools(), true);
    const fill = byId('table-fill');
    fill.focus();
    fill.click();
    const hex = byId('editor-color-palette').querySelector('[aria-label="Hex color"]');
    hex.value = '#a1b2c3';
    key(hex, 'Enter');
    assert.equal(document.activeElement, first);
    const clipboard = objectClipboard();
    assert.equal(clipboard.dispatch(first, 'copy'), false);
    assert.equal(clipboard.entries.get('text/plain'), 'First');
    assert.equal(clipboard.dispatch(canvas, 'copy'), false);
    assert.equal(clipboard.entries.get('text/plain'), 'First\tSecond');
    const html = document.createElement('template');
    html.innerHTML = clipboard.entries.get('text/html');
    assert.deepEqual([...html.content.querySelectorAll('td')].map(cell => cell.style.backgroundColor), ['rgb(161, 178, 195)', '']);
    pending.resolve(Response.json(saved));
    await setImmediate();
    assert.equal(canvas.querySelector('td').style.backgroundColor, 'rgb(161, 178, 195)');
});

for (const outcome of ['rejected', 'unchanged', 'without proof']) {
    test(`Slides discards queued Undo after a table fill returns ${outcome}`, async t => {
        const pending = Promise.withResolvers();
        const initial = tableDraftRevision('v1');
        const prior = proof(tableDraftRevision('v2'));
        const priorCell = prior.deck.slides[0].shapes[1].table.rows[0].cells[0];
        priorCell.fill = '#112233';
        const unproven = tableDraftRevision('v3');
        unproven.deck.slides[0].shapes[1].table.rows[0].cells[0].fill = '#A1B2C3';
        const editor = await openEditor(t, [initial, prior, () => pending.promise]);
        const { byId, requests } = editor;
        byId('canvas').querySelector('td').click();
        editor.controlValue('table-fill-home', '#112233');
        await setImmediate();
        const olderFill = postEdit('v1', 'tableFill', 0,
            { shape: 8, row: 0, column: 0, rows: 1, columns: 1, color: '#112233' });
        assert.deepEqual(requests, [get, olderFill]);

        editor.controlValue('table-fill-home', '#a1b2c3');
        await setImmediate();
        const newFill = chained(postEdit('v2', 'tableFill', 0,
            { shape: 8, row: 0, column: 0, rows: 1, columns: 1, color: '#A1B2C3' }));
        assert.deepEqual(requests, [get, olderFill, newFill]);
        assert.equal(byId('undo').disabled, false);
        byId('undo').click();
        pending.resolve(outcome === 'rejected' ? Response.json({ error: 'Rejected' }, { status: 422 }) :
            Response.json(outcome === 'unchanged' ? prior : unproven));
        await setImmediate();
        assert.deepEqual(requests, [get, olderFill, newFill]);
        assert.equal(byId('undo').disabled, outcome === 'without proof');
        assert.equal(byId('canvas').querySelector('td').style.backgroundColor,
            outcome === 'without proof' ? 'rgb(161, 178, 195)' : 'rgb(17, 34, 51)');
    });
}

test('Slides addresses a merged cell by its origin and reports a conflicted range format', async t => {
    const data = sizedTable('v1');
    const rows = data.deck.slides[0].shapes[1].table.rows;
    rows[0].cells[0].rowSpan = 2;
    rows[1].cells.shift();
    const saved = structuredClone(data);
    saved.version = 'v2';
    saved.csrfToken = 'token-v2';
    saved.deck.slides[0].shapes[1].table.rows[0].cells[0].format = { align: 'right' };
    const { byId, document, key, requests } = await openEditor(t, [data, saved, conflict()]);
    const canvas = byId('canvas');
    canvas.querySelector('td[data-row="1"]').click();
    key(document.activeElement, 'ArrowLeft');
    document.querySelector('[data-align="right"]').click();
    await setImmediate();
    assert.equal(document.activeElement, canvas.querySelector('td'));
    key(document.activeElement, 'ArrowRight', { shiftKey: true });
    byId('strike').click();
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'tableTextFormat', 0, { shape: 8, row: 0, column: 0, tableFormat: { align: 'right' } }),
        postEdit('v2', 'tableTextFormat', 0,
            { shape: 8, row: 0, column: 0, rows: 2, columns: 2, tableFormat: { strike: true } })]);
    assert.equal(byId('bold').disabled, true);
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /rows: 2\ncolumns: 2\nstrike: true/);
    assert.match(original.value, /First cell: First\nstrike: false/);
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
    const original = revision('v1');
    const drawn = revision('v2');
    const pictured = revision('v3');
    const inserted = { ...shape(['Callout']), id: 9 };
    drawn.deck.slides[0].shapes.push(inserted);
    pictured.deck.slides[0].shapes.push(inserted, { ...shape([]), id: 10, drawing: { image: 0 } });
    const existing = 'data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';
    for (const data of [original, drawn, pictured]) {
        const index = Number(data === pictured);
        data.deck.images = index ? ['data:image/png;base64,' + picture, existing] : [existing];
        data.deck.slides[1].shapes.push({ ...shape([]), id: 8, drawing: { image: index } });
    }
    const editor = await openEditor(t, [original, proof(drawn), proof(pictured),
        proof({ ...drawn, version: 'v4', csrfToken: 'token-v4' }), proof({ ...original, version: 'v5' })]);
    const existingImage = editor.byId('thumbnails').children[1].querySelector('img');
    editor.menuAction('insert-shape', 'Customize shape…');
    assert.equal(editor.byId('shape-type').value, 'rect');
    assert.equal(editor.byId('shape-fill').disabled, false);
    editor.controlValue('shape-type', 'textBox');
    assert.equal(editor.byId('shape-fill').disabled, true);
    editor.byId('shape-dialog').querySelector('[value="cancel"]').click();
    editor.menuAction('insert-shape', 'Customize shape…');
    assert.equal(editor.byId('shape-type').value, 'rect');
    assert.equal(editor.byId('shape-fill').disabled, false);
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
        value: [pictureFile(window)],
    });
    input.dispatchEvent(new window.Event('change', { bubbles: true }));
    for (let i = 0; i < 8 && editor.requests.length < 3; i++) await setImmediate();
    await setImmediate();

    assert.deepEqual(editor.requests, [get,
        postEdit('v1', 'insertShape', 0, { type: 'ellipse', text: 'Callout', color: '#123ABC' }),
        chained(postEdit('v2', 'insertImage', 0, { data: picture }))]);
    assert.equal(editor.byId('canvas').querySelector('[data-selected] img').src, pictured.deck.images[0]);
    assert.ok(existingImage.isConnected);
    assert.equal(existingImage.src, existing);
    editor.byId('next').click();
    assert.equal(editor.byId('canvas').querySelector('img').src, existing);
    editor.byId('undo').click();
    await setImmediate();
    assert.equal(editor.byId('position').value, 'Slide 2 of 2');
    assert.equal(editor.byId('canvas').querySelector('img').src, existing);
    assert.deepEqual(editor.requests.at(-1), restore('v3'));
    editor.byId('previous').click();
    assert.deepEqual(editor.values().at(-1), 'Callout');
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v4', 'v2'));
    assert.equal(editor.values().length, 3);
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

test('Slides stops after a lost response', async t => {
    const editor = await openEditor(t, [revision('v1'), () => Promise.reject(new TypeError('Connection lost'))]);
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
