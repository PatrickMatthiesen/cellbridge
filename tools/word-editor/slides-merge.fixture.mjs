import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, sessionScript, iconsScript, toolbarScript, colorsScript, chartScript, menuScript, slidesScript] = await Promise.all(
    ['Slides.html', 'editor-session.js', 'editor-icons.js', 'editor-toolbar.js', 'editor-colors.js', 'workbook-charts.js', 'editor-menu.js', 'slides.js']
        .map(readAsset));

export const shape = paragraphs => ({
    id: 1, x: 0, y: 0, width: 50, height: 50, fontSize: 10, bold: false, color: null,
    paragraphs: paragraphs.map(text => ({ text, readOnly: false })),
});

export function revision(version, texts = ['Title', 'Detail', 'Footer', 'Another slide']) {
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

export const conflict = () => Response.json({ error: 'The presentation changed.' }, { status: 409 });
export const get = { method: 'GET' };
export const change = (paragraph, text, format) => ({ slide: 0, shape: 1, paragraph, text, ...(format && { format }) });
export const post = (version, ...changes) => ({ method: 'POST', token: `token-${version}`, body: { version, changes } });
export const postEdit = (version, kind, slide, fields = {}) =>
    ({ method: 'POST', token: `token-${version}`, body: { version, edit: { kind, slide, ...fields } } });
export const proof = data => ({ ...data, history: 'proof-' + data.version });
export const chained = request => ({ ...request, body: proof(request.body) });
export const restore = (version, target = version) => ({
    method: 'POST', token: 'token-' + version, body: proof({ version, restore: 'proof-' + target }),
});
export const presenceRevision = (version, texts) => ({ ...revision(version, texts), presenceScope: 'presence-deck' });
export const formatFingerprint = (...runs) => createHash('sha256').update(JSON.stringify(runs)).digest('hex');

export function groupedRevision(version, texts) {
    const data = revision(version, texts);
    const shapes = data.deck.slides[0].shapes;
    Object.assign(shapes[0], {
        id: 12, groupPath: [9, 10], groupMatrix: { a: 0, b: 2, c: -1, d: 0 },
    });
    shapes.push(shape(['Outside the group']));
    return data;
}

export const groupedChange = (paragraph, text, format) => ({ ...change(paragraph, text, format), shape: 12 });

export const firstSlide = [256, 'First slide'];
export const secondSlide = [257, 'Second slide'];
export const thirdSlide = [258, 'Third slide'];

export function identifiedRevision(version, slides = [firstSlide, secondSlide, thirdSlide]) {
    const data = presenceRevision(version);
    data.deck.slides = slides.map(([slideId, text]) => ({
        slideId, shapes: [shape([text])], hasUnsupportedContent: false,
    }));
    return data;
}

export function placeholderShape(role, id = role, text = '') {
    const title = role === -1;
    return {
        ...shape([text]), id, role, x: 7.5, y: title ? 10 : 31, width: 85, height: title ? 18 : 55,
        fontSize: title ? 40 : 24, bold: title,
    };
}

export function withAppendedSlide(data, shapes = [placeholderShape(-1), placeholderShape(-2)]) {
    data.deck.slides.push({ slideId: 259, shapes, hasUnsupportedContent: false });
    return proof(data);
}

export async function openEditor(t, responders, {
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

export function assertThumbnailLabel(button, number, section) {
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

export function notesRevision(version, first = 'Internal agenda', second = '') {
    const data = identifiedRevision(version, [firstSlide, secondSlide]);
    delete data.presenceScope;
    data.deck.slides[0].notes = { text: first };
    data.deck.slides[1].notes = { text: second };
    return data;
}

export function slideCommands(document) {
    const detail = { origin: document.activeElement, items: [], suggested: [] };
    document.dispatchEvent(new document.defaultView.CustomEvent('editorcommands', { detail }));
    assert.equal(new Set(detail.items.map(item => item.id)).size, detail.items.length);
    return { ...detail, command: id => detail.items.find(item => item.id === id),
        destinations: detail.items.filter(item => item.navigate) };
}

export function chartPointRevision(version, value = 0.95) {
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

export function unloadBlocked({ document: { defaultView: window } }) {
    return !window.dispatchEvent(new window.Event('beforeunload', { cancelable: true }));
}

export function openPointChart(editor) {
    editor.byId('thumbnails').children[3].click();
    editor.byId('canvas').querySelector('.slide-chart-data').click();
    return editor.byId('chart-values').tBodies[0].rows[2].cells[2];
}

export function objectClick(target, modifiers) {
    target.dispatchEvent(new target.ownerDocument.defaultView.MouseEvent('click', {
        bubbles: true, cancelable: true, ...modifiers,
    }));
}

export function drawingPointer(editor) {
    const canvas = editor.byId('canvas');
    const { DOMRect, PointerEvent } = editor.document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(-100, 20, 1600, 800);
    return (type, clientX, clientY, pointerId = 1, target = canvas) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId, button: 0, bubbles: true, cancelable: true,
    }));
}

export const isMenuItemDisabled = item => item.disabled || item.getAttribute('aria-disabled') === 'true';

export function openSlideMenu(document) {
    return [...document.querySelectorAll('[role="menu"]')].find(menu => !menu.closest('[hidden], [aria-hidden="true"]'));
}

export function slideMenuItems(document) {
    const menu = openSlideMenu(document);
    assert.ok(menu, 'Expected an open slide menu');
    return new Map([...menu.querySelectorAll('[role="menuitem"]')].map(item => [
        item.getAttribute('aria-label') ?? item.textContent.trim(), item,
    ]));
}

export function assertGroupedArrangeMenu(document, context = false) {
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

export function rightClick(target) {
    const { MouseEvent } = target.ownerDocument.defaultView;
    return target.dispatchEvent(new MouseEvent('contextmenu', {
        bubbles: true, cancelable: true, button: 2, clientX: 120, clientY: 100,
    }));
}

export function objectClipboard() {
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

export const picture = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jPscAAAAASUVORK5CYII=';

export function pictureFile(window) {
    return new window.File([Buffer.from(picture, 'base64')], 'picture.png', { type: 'image/png' });
}

export const firstPosition = { shape: 1, x: 10, y: 20 };
export const secondPosition = { shape: 8, x: 45, y: 36 };

export function multiObjectRevision(version, first = firstPosition, second = secondPosition) {
    const data = identifiedRevision(version);
    delete data.presenceScope;
    const objects = data.deck.slides[0].shapes;
    Object.assign(objects[0], { x: first.x, y: first.y, width: 20, height: 14 });
    objects.push({ ...shape([]), id: 8, x: second.x, y: second.y, width: 30, height: 22 });
    return data;
}

export function tableDraftRevision(version, texts) {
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

export function sizedTable(version, width = 22, height = 10) {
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
