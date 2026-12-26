import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [html, ...scripts] = await Promise.all(['Slides.html', 'editor-session.js', 'editor-toolbar.js',
    'editor-colors.js', 'workbook-charts.js', 'slides.js'].map(readAsset));

async function openEditor(t) {
    const { window } = new JSDOM(html.replaceAll('{{assets}}', '/assets/v1'), {
        url: 'https://cellbridge.test/slides', runScripts: 'outside-only',
    });
    const audience = new JSDOM().window;
    closeAfterTest(t, window, undefined, audience);
    const shape = { id: 1, x: 0, y: 0, width: 80, height: 45, fontSize: 10, paragraphs: [] };
    const slides = ['First', 'Second'].map((text, index) => ({
        slideId: index + 256, notes: { text: 'Private ' + text },
        shapes: [{ ...shape, paragraphs: [{ text, readOnly: false }] }],
    }));
    slides[0].shapes.push({ ...shape, id: 2, drawing: { image: 0, rotation: 0 } });
    slides[1].shapes.push({ ...shape, id: 2, chart: {
        kind: 'column', title: 'Water use', labels: ['North'], series: [{ name: 'Measured', values: [25] }],
    } });
    window.fetch = async () => Response.json({
        name: 'Deck', version: 'v1', csrfToken: 'csrf', canEdit: true,
        deck: { width: 160, height: 90, slides, images: ['data:image/png;base64,AAAA'] },
    });
    window.TextEncoder = TextEncoder;
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.open = () => audience;
    let elapsed = 0, tick;
    window.performance.now = () => elapsed;
    window.setInterval = callback => { tick = callback; return 42; };
    window.clearInterval = id => { if (id === 42) tick = undefined; };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    const get = selector => window.document.querySelector(selector);
    assert.equal(get('#save-status').textContent, 'Saved', get('#message').textContent);
    return {
        window, audience, get,
        advance() { elapsed += 61000; tick(); },
        stopped() { assert.equal(tick, undefined); },
    };
}

function key(page, key) {
    page.document.body.dispatchEvent(new page.KeyboardEvent('keydown', { bubbles: true, cancelable: true, key }));
}

test('Presenter view shares only the current slide, keeps drafts private and navigates from either window', async t => {
    const { window, audience, get, advance, stopped } = await openEditor(t);
    const page = audience.document;
    get('#notes-toggle').click();
    const draft = 'Private <b>cue</b>';
    get('#notes-text').value = draft;
    get('#notes-text').dispatchEvent(new window.Event('input', { bubbles: true }));
    get('#presenter-view').click();
    assert.equal(page.querySelector('link').href, 'https://cellbridge.test/assets/v1/slides.css');
    assert.equal(page.querySelector('#audience-slide img').src, get('#canvas img').src);
    assertNoNode(page.querySelector('textarea, input, script, .selectable'));
    assert.doesNotMatch(page.documentElement.outerHTML, /Private|Second|Water use/);
    assert.equal(get('#presenter-notes').textContent, draft);
    assert.equal(get('#presenter-notes b'), null);
    const chart = get('#presenter-next .shape-chart svg').outerHTML;
    advance();
    assert.equal(get('#presenter-timer').textContent, '00:01:01');
    get('#next').click();
    assert.equal(page.querySelector('.shape-chart svg').outerHTML, chart);
    assert.doesNotMatch(page.documentElement.outerHTML, /Private|First|slide-chart-data/);
    assert.equal(get('#presenter-next').hidden, true);
    assert.equal(get('#presenter-notes').textContent, 'Private Second');
    key(audience, 'Home');
    assert.equal(get('#presenter-notes').textContent, draft);
    key(window, 'ArrowRight');
    assert.match(page.body.textContent, /Second/);
    key(window, 'ArrowLeft');
    key(audience, 'Escape');
    stopped();
    assert.equal(get('#presenter-side'), null);
    assertSameNode(window.document.activeElement, get('#presenter-view'));
    assert.equal(get('#notes-text').value, draft);
    assert.equal(get('#save-status').textContent, 'Unsaved changes');
    assert.equal(audience.document, undefined);
});

test('blocked pop-ups preserve field selection and leave one-screen presentation available', async t => {
    const { window, get, stopped } = await openEditor(t);
    const field = get('#canvas textarea');
    field.focus();
    field.setSelectionRange(1, 3);
    window.open = () => null;
    get('#presenter-view').click();
    assert.match(get('#object-command-status').textContent, /pop-ups/);
    assert.equal(get('#canvas textarea'), field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [1, 3]);
    get('#present').click();
    assert.ok(get('body.presenting:not(.presenter)'));
    key(window, 'Escape');
    assertSameNode(window.document.activeElement, get('#present'));
    stopped();
});

test('only the audience enters full screen and leaving it restores editing on the selected slide', async t => {
    const { window, audience, get, stopped } = await openEditor(t);
    const page = audience.document;
    page.fullscreenEnabled = true;
    page.documentElement.requestFullscreen = async () => {
        page.fullscreenElement = page.documentElement;
        page.dispatchEvent(new audience.Event('fullscreenchange'));
    };
    window.document.documentElement.requestFullscreen = () => assert.fail('Unexpected full screen in editor');
    get('#next').click();
    get('#presenter-view').click();
    page.querySelector('#audience-fullscreen').click();
    assert.equal(page.fullscreenElement, page.documentElement);
    assert.match(page.body.textContent, /Second/);
    page.fullscreenElement = null;
    page.dispatchEvent(new audience.Event('fullscreenchange'));
    stopped();
    assert.equal(get('#canvas textarea').value, 'Second');
    assert.equal(get('#presenter-timer'), null);
});

for (const state of ['closed', 'cross-origin']) {
    test('Presenter view exits when the audience window becomes ' + state, async t => {
        const { window, audience, get, advance, stopped } = await openEditor(t);
        const popup = { document: audience.document, close: () => assert.fail('Do not close a different page') };
        window.open = () => popup;
        get('#presenter-view').click();
        assert.ok(get('body.presenter'));
        if (state === 'closed') popup.closed = true;
        else Object.defineProperty(popup, 'document', { get() { throw new DOMException('Cross-origin', 'SecurityError'); } });
        advance();
        stopped();
        assert.ok(get('#canvas textarea'));
        assert.equal(get('body.presenting'), null);
    });
}
