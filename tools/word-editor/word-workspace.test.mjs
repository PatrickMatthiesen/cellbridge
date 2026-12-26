import assert from 'node:assert/strict';
import { assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';

const [markup, script] = await Promise.all(['Word.html', 'word-workspace.js'].map(readAsset));

function openWorkspace(t) {
    const { window } = new JSDOM(markup, { runScripts: 'outside-only' });
    closeAfterTest(t, window);
    const { document } = window;
    const byId = id => document.getElementById(id);
    const workspace = byId('workspace');
    const editor = byId('editor');
    const scroller = document.documentElement;
    const nav = byId('browser-page-nav');
    const pageNumber = byId('browser-page');
    const zoom = byId('zoom');
    const layer = document.createElement('div');
    layer.className = 'word-pages';
    editor.append(layer);
    workspace.hidden = false;
    let width = 400;
    let scrollCalls = 0;
    let measurements = 0;
    let maxScroll = 30_000;
    let resize;
    let refresh;
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.ResizeObserver = class {
        constructor(callback) { resize = callback; }
        observe() {}
    };
    window.requestAnimationFrame = callback => {
        assert.equal(refresh, undefined);
        refresh = callback;
        return 1;
    };
    window.scrollBy = ({ top }) => {
        scrollCalls++;
        window.scrollY = Math.max(0, Math.min(window.scrollY + top, maxScroll));
    };
    Object.defineProperties(document, { scrollingElement: { value: scroller } });
    Object.defineProperties(scroller, {
        clientHeight: { value: 720 },
        scrollHeight: { get: () => maxScroll + scroller.clientHeight },
    });
    Object.defineProperty(editor.parentElement, 'clientWidth', { get: () => width });
    Object.defineProperty(byId('word-status-bar'), 'offsetHeight', { value: 50 });
    byId('editor-chrome').getBoundingClientRect = () => new window.DOMRect(0, 0, width, 92);

    function flush() {
        const callback = refresh;
        refresh = undefined;
        callback?.();
    }
    function layout() {
        editor.dispatchEvent(new window.Event('word-pagination'));
        flush();
    }
    window.eval(script);
    return {
        byId, pageNumber, nav, zoom, scroller, layout, flush,
        get scrollY() { return window.scrollY; },
        get scrollCalls() { return scrollCalls; },
        get measurements() { return measurements; },
        set maxScroll(value) { maxScroll = value; },
        paginate(total) {
            layer.replaceChildren(...Array.from({ length: total }, (_, index) => {
                const frame = document.createElement('div');
                frame.className = 'word-page-frame';
                frame.getBoundingClientRect = () => {
                    measurements++;
                    const scale = Number(scroller.style.getPropertyValue('--zoom')) || 1;
                    return new window.DOMRect(0, 100 + 420 * index * scale - window.scrollY, width, 400 * scale);
                };
                return frame;
            }));
            layout();
        },
        scroll(top) {
            window.scrollY = top;
            window.dispatchEvent(new window.Event('scroll'));
            flush();
        },
        resize(widthPx) {
            width = widthPx;
            resize();
            flush();
        },
        enter(value) {
            pageNumber.value = value;
            pageNumber.dispatchEvent(new window.Event('input'));
        },
        submit() {
            nav.dispatchEvent(new window.Event('submit', { cancelable: true }));
        },
        changeZoom(value) {
            zoom.value = value;
            zoom.dispatchEvent(new window.Event('change'));
        },
    };
}

test('browser page navigation follows scroll and pagination without measuring every page', t => {
    const workspace = openWorkspace(t);
    workspace.paginate(1);
    assert.equal(workspace.nav.hidden, false);
    assert.equal(workspace.pageNumber.disabled, true);
    workspace.paginate(64);
    assert.equal(workspace.nav.hidden, false);
    assert.equal(workspace.pageNumber.disabled, false);
    assert.equal(workspace.byId('browser-page-count').textContent, '64');
    const previousMeasurements = workspace.measurements;
    workspace.scroll(420 * 44);
    assert.equal(workspace.pageNumber.value, '45');
    assert.ok(workspace.measurements - previousMeasurements <= 8);
    assert.equal(workspace.scrollCalls, 0);

    workspace.pageNumber.focus();
    workspace.paginate(1);
    assert.equal(workspace.nav.hidden, false);
    assert.equal(workspace.pageNumber.disabled, true);
    assertSameNode(workspace.zoom.ownerDocument.activeElement, workspace.zoom);
});

test('page jumps validate the input and keep the requested page selected when scrolling clamps', t => {
    const workspace = openWorkspace(t);
    workspace.paginate(4);
    workspace.maxScroll = 900;
    workspace.pageNumber.focus();
    workspace.enter('2.5');
    workspace.submit();
    assert.match(workspace.pageNumber.validationMessage, /1 to 4/);
    assert.equal(workspace.scrollCalls, 0);
    workspace.enter('4');
    workspace.scroll(100);
    assert.equal(workspace.pageNumber.value, '4');
    workspace.submit();
    assert.equal(workspace.pageNumber.validationMessage, '');
    assert.equal(workspace.scrollY, 900);
    assert.equal(workspace.pageNumber.value, '4');
    workspace.scroll(840);
    assert.equal(workspace.pageNumber.value, '3');
});

test('the status bar stays outside the toolbar in Focus mode and obscured page jumps fall back to the visible page', t => {
    const workspace = openWorkspace(t);
    workspace.paginate(4);
    const statusBar = workspace.byId('word-status-bar');
    assert.ok(statusBar.contains(workspace.nav));
    assert.ok(statusBar.contains(workspace.zoom));
    assert.ok(statusBar.contains(workspace.byId('word-count')));
    assert.ok(workspace.byId('tools').contains(workspace.byId('print')));
    workspace.byId('focus-mode').click();
    assert.ok(statusBar.ownerDocument.body.classList.contains('focused'));
    assert.equal(workspace.pageNumber.disabled, false);
    assert.equal(workspace.zoom.disabled, false);

    workspace.maxScroll = 680;
    workspace.enter('4');
    workspace.submit();
    assert.equal(workspace.scrollY, 680);
    assert.equal(workspace.pageNumber.value, '2');
});

test('zoom keeps the current page in view and Fit width responds to column resize without scrolling', t => {
    const workspace = openWorkspace(t);
    workspace.paginate(4);
    workspace.scroll(840);
    workspace.changeZoom('0.75');
    workspace.layout();
    assert.equal(workspace.scrollY, 630);
    assert.equal(workspace.pageNumber.value, '3');

    workspace.scroller.style.setProperty('--page-width', '600pt');
    workspace.changeZoom('fit-width');
    workspace.layout();
    assert.equal(workspace.scroller.style.getPropertyValue('--zoom'), '0.5');
    assert.equal(workspace.byId('zoom-slider').valueAsNumber, 50);
    assert.equal(workspace.scrollY, 420);
    const previousScrolls = workspace.scrollCalls;
    workspace.resize(560);
    workspace.layout();
    assert.equal(workspace.scroller.style.getPropertyValue('--zoom'), '0.7');
    assert.equal(workspace.byId('zoom-slider').valueAsNumber, 70);
    assert.equal(workspace.scrollCalls, previousScrolls);
    assert.ok(workspace.byId('zoom-out').disabled);
    workspace.byId('zoom-in').click();
    assert.equal(workspace.zoom.value, '0.75');
    assert.equal(workspace.scroller.style.getPropertyValue('--zoom'), '0.75');

    workspace.changeZoom('1');
    workspace.scroll(0);
    workspace.layout();
    assert.equal(workspace.scrollY, 0);
    assert.equal(workspace.scrollCalls, previousScrolls);
});

test('Word File uses the browser print dialog for PDF and View can exit focus mode from the header', t => {
    const { byId, flush } = openWorkspace(t);
    const document = byId('editor').ownerDocument;
    let printed = 0;
    document.defaultView.print = () => printed++;
    flush();
    byId('word-export-pdf').click();
    assert.match(byId('word-export-pdf').textContent, /Print/);
    assert.equal(printed, 1);
    byId('print').click();
    assert.equal(printed, 2);
    byId('focus-mode').click();
    assert.equal(byId('word-exit-focus').hidden, false);
    assert.ok(document.body.classList.contains('focused'));
    byId('word-exit-focus').click();
    assert.equal(byId('word-exit-focus').hidden, true);
    assert.ok(!document.body.classList.contains('focused'));
});
