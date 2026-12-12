import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { Script } from 'node:vm';

const source = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/editor-session.js', import.meta.url);
const script = new Script(await readFile(source, 'utf8'), { filename: source.pathname });
const editorUrl = 'https://cellbridge.test/edit/word/1';
const libraryUrl = 'https://cellbridge.test/library';
const openerUrl = 'https://cellbridge.test/files?folder=reports&view=list';

class BackLink extends EventTarget {
    constructor(href) {
        super();
        this.href = href;
    }

    getAttribute(name) {
        return this[name] ?? null;
    }

    hasAttribute(name) {
        return this.getAttribute(name) !== null;
    }

    removeAttribute(name) {
        delete this[name];
    }
}

function openSession(t, {
    url = editorUrl,
    href = '/library',
    referrer = '',
    previous,
    onSave = attempt => attempt.commit(),
} = {}) {
    t.mock.timers.enable({ apis: ['setTimeout'] });

    const saved = [];
    const navigated = [];
    const link = new BackLink(href);
    const destination = new URL(url);
    const window = Object.assign(new EventTarget(), {
        location: { href: url, origin: destination.origin, assign: value => navigated.push(value) },
        navigation: previous ? {
            currentEntry: { index: 2 },
            entries: () => [{ index: 1, key: 'previous', url: previous }],
            traverseTo(key) {
                assert.equal(key, 'previous');
                navigated.push('history');
                return { committed: Promise.resolve() };
            },
        } : undefined,
        setTimeout,
        clearTimeout,
    });
    const document = Object.assign(new EventTarget(), {
        baseURI: url,
        referrer,
        querySelector(selector) {
            assert.equal(selector, 'a.library-link');
            return link;
        },
        visibilityState: 'visible',
    });
    script.runInNewContext({ document, window, URL });

    let value = 'original';
    let persisted = value;
    const session = window.CellBridgeSession({
        dirty: () => value !== persisted,
        async save(automatic) {
            const snapshot = value;
            saved.push({ automatic, value: snapshot });
            return onSave({ automatic, post: session.post, commit: () => { persisted = snapshot; } });
        },
    });

    return {
        document, link, window, saved, navigated,
        flush: session.flush,
        get recoveryMessage() { return session.recoveryMessage; },
        edit(text, notify = true) {
            value = text;
            if (notify) session.changed();
        },
        async advance(ms) {
            t.mock.timers.tick(ms);
            await setImmediate();
        },
        click(options) {
            const event = Object.assign(new Event('click', { cancelable: true }), { button: 0 }, options);
            link.dispatchEvent(event);
            return event;
        },
        hide() {
            document.visibilityState = 'hidden';
            document.dispatchEvent(new Event('visibilitychange'));
        },
        warnsBeforeUnload() {
            const event = new Event('beforeunload', { cancelable: true });
            window.dispatchEvent(event);
            return event.defaultPrevented;
        },
    };
}

function deferred() {
    let resolve;
    const promise = new Promise(done => { resolve = done; });
    return { promise, resolve };
}

test('autosave debounces edits and cancels when undo restores the saved version', async t => {
    const session = openSession(t);
    session.edit('first');
    await session.advance(1000);
    session.edit('second');
    await session.advance(1499);
    assert.deepEqual(session.saved, []);
    await session.advance(1);
    assert.deepEqual(session.saved, [{ automatic: true, value: 'second' }]);

    session.edit('third');
    session.edit('second');
    await session.advance(1500);
    assert.equal(session.saved.length, 1);
    assert.equal(session.warnsBeforeUnload(), false);
});

test('changes during an autosave keep their debounce and save serially', async t => {
    const first = deferred();
    const second = deferred();
    const requests = [first, second];
    const session = openSession(t, {
        async onSave({ commit }) {
            await requests.shift().promise;
            commit();
        },
    });
    session.edit('first');
    await session.advance(1500);
    session.edit('second');
    first.resolve();
    await setImmediate();
    await session.advance(1499);
    assert.equal(session.saved.length, 1);
    await session.advance(1);
    session.edit('third');
    await session.advance(1500);
    assert.equal(session.saved.length, 2);

    // Let the third save complete immediately once the second request finishes.
    requests.push({ promise: Promise.resolve() });
    second.resolve();
    await setImmediate();
    assert.deepEqual(session.saved, [
        { automatic: true, value: 'first' },
        { automatic: true, value: 'second' },
        { automatic: true, value: 'third' },
    ]);
    assert.equal(session.warnsBeforeUnload(), false);
});

test('manual flush shares requests and saves changes that arrived during autosave', async t => {
    const first = deferred();
    const session = openSession(t, {
        async onSave({ automatic, commit }) {
            if (automatic) await first.promise;
            commit();
        },
    });
    session.edit('auto');
    await session.advance(1500);
    session.edit('manual');
    const flush = session.flush();
    assert.equal(session.flush(), flush);
    assert.equal(session.saved.length, 1);

    first.resolve();
    assert.equal(await flush, true);
    assert.deepEqual(session.saved, [
        { automatic: true, value: 'auto' },
        { automatic: false, value: 'manual' },
    ]);
    assert.equal(await session.flush(), true);
    await session.advance(3000);
    assert.equal(session.saved.length, 2);
});

test('a void save that leaves edits dirty requires a new edit or a manual retry', async t => {
    const session = openSession(t, {
        onSave({ automatic, commit }) {
            if (!automatic) commit();
        },
    });
    session.edit('unsaved');
    await session.advance(1500);
    session.hide();
    await session.advance(15000);
    assert.deepEqual(session.saved, [{ automatic: true, value: 'unsaved' }]);
    assert.equal(session.warnsBeforeUnload(), true);
    assert.equal(await session.flush(), true);
    assert.equal(session.saved.length, 2);
});

test('hiding the page attempts an early save and leaves the unload guard until it completes', async t => {
    const pending = deferred();
    const session = openSession(t, {
        async onSave({ commit }) {
            await pending.promise;
            commit();
        },
    });
    assert.equal(session.warnsBeforeUnload(), false);
    session.edit('edited');
    session.hide();
    await setImmediate();
    assert.deepEqual(session.saved, [{ automatic: true, value: 'edited' }]);
    assert.equal(session.warnsBeforeUnload(), true);
    pending.resolve();
    await session.advance(1500);
    assert.equal(session.saved.length, 1);
    assert.equal(session.warnsBeforeUnload(), false);
});

test('composition suspends autosave and restarts the debounce on compositionend', async t => {
    const session = openSession(t);
    session.edit('precomposition');
    session.document.dispatchEvent(new Event('compositionstart'));
    session.edit('composing');
    session.hide();
    await session.advance(3000);
    assert.deepEqual(session.saved, []);
    session.document.dispatchEvent(new Event('compositionend'));
    session.edit('composed');
    await session.advance(1500);
    assert.deepEqual(session.saved, [{ automatic: true, value: 'composed' }]);
});

test('Back checks the active draft and traverses proven opener history after it saves', async t => {
    const pending = deferred();
    const session = openSession(t, {
        referrer: openerUrl,
        previous: openerUrl + '#selected-file',
        async onSave({ commit }) {
            await pending.promise;
            commit();
        },
    });
    assert.equal(session.link.href, openerUrl);
    session.edit('active draft', false);
    assert.equal(session.click().defaultPrevented, true);
    session.click();
    await setImmediate();
    assert.deepEqual(session.saved, [{ automatic: false, value: 'active draft' }]);
    assert.deepEqual(session.navigated, []);
    pending.resolve();
    await setImmediate();
    assert.deepEqual(session.navigated, ['history']);
});

test('Back saves an edit committed by a later click handler', async t => {
    const session = openSession(t);
    session.link.addEventListener('click', () => session.edit('active draft', false));
    session.click();
    await setImmediate();
    assert.deepEqual(session.saved, [{ automatic: false, value: 'active draft' }]);
    assert.deepEqual(session.navigated, [libraryUrl]);
});

test('Back stays on the page after the in-flight save fails and can be retried', async t => {
    const pending = deferred();
    const session = openSession(t, {
        async onSave({ automatic, commit }) {
            if (automatic) return pending.promise;
            commit();
        },
    });
    session.edit('autosave');
    await session.advance(1500);
    session.click();
    session.edit('later edit');
    pending.resolve(false);
    await setImmediate();
    assert.deepEqual(session.saved, [{ automatic: true, value: 'autosave' }]);
    assert.deepEqual(session.navigated, []);

    session.click();
    await setImmediate();
    assert.deepEqual(session.saved.at(-1), { automatic: false, value: 'later edit' });
    assert.deepEqual(session.navigated, [libraryUrl]);
});

test('Back stays on the page when its own save throws or leaves the editor dirty', async t => {
    let attempt = 0;
    const session = openSession(t, {
        onSave() {
            if (++attempt === 1) throw new Error('Save failed');
        },
    });
    session.edit('unsaved');
    session.click();
    await setImmediate();
    session.click();
    await setImmediate();
    assert.equal(session.saved.length, 2);
    assert.deepEqual(session.navigated, []);
    assert.equal(session.warnsBeforeUnload(), true);
});

test('uncertain POST outcomes block queued autosaves, manual saves, and Back', async t => {
    const failures = [
        ['missing response', new TypeError('Network error')],
        ['request timeout', Object.assign(new Error('Request Timeout'), { status: 408 })],
        ['service unavailable', Object.assign(new Error('Unavailable'), { status: 503 })],
        ['invalid success body', Object.assign(new Error('Invalid response'), { status: 200 })],
    ];
    for (const [name, error] of failures) {
        await t.test(name, async subtest => {
            const pending = deferred();
            const session = openSession(subtest, {
                onSave: ({ post }) => post(async () => {
                    await pending.promise;
                    throw error;
                }),
            });
            session.edit('submitted');
            await session.advance(1500);
            session.edit('newer local edit');
            await session.advance(1500);
            pending.resolve();
            await setImmediate();
            assert.match(session.recoveryMessage, /Copy your edits, then reopen/);
            assert.equal(session.warnsBeforeUnload(), true);

            session.edit('another local edit');
            session.hide();
            await session.advance(1500);
            assert.equal(await session.flush(), false);
            assert.equal(session.click().defaultPrevented, true);
            await setImmediate();
            assert.deepEqual(session.saved, [{ automatic: true, value: 'submitted' }]);
            assert.deepEqual(session.navigated, []);

            session.edit('original');
            assert.equal(await session.flush(), false);
            assert.equal(session.click().defaultPrevented, true);
            await setImmediate();
            assert.deepEqual(session.navigated, []);
        });
    }
});

test('a 423 POST rejection can be retried', async t => {
    let locked = true;
    const session = openSession(t, {
        onSave: ({ post, commit }) => post(() => {
            if (locked) throw Object.assign(new Error('Locked'), { status: 423 });
            commit();
        }),
    });
    session.edit('unsaved');
    assert.equal(await session.flush(), false);
    assert.equal(session.recoveryMessage, '');
    locked = false;
    assert.equal(await session.flush(), true);
    assert.equal(session.saved.length, 2);
});

test('Back uses the server link for explicit return URLs or cross-origin referrers', async t => {
    const cases = [
        ['explicit return URL', { url: editorUrl + '?returnUrl=%2Flibrary', referrer: openerUrl, previous: openerUrl }],
        ['case-insensitive query key', { url: editorUrl + '?ReturnURL=%2Flibrary', referrer: openerUrl }],
        ['cross-origin referrer', { referrer: 'https://outside.test/files', previous: 'https://outside.test/files' }],
        ['direct link', {}],
    ];
    for (const [name, options] of cases) {
        await t.test(name, async subtest => {
            const session = openSession(subtest, options);
            assert.equal(session.link.href, '/library');
            assert.equal(session.click().defaultPrevented, true);
            await setImmediate();
            assert.deepEqual(session.navigated, [libraryUrl]);
        });
    }
});

test('Back falls back to the full referrer URL when history differs and leaves modifier clicks alone', async t => {
    const session = openSession(t, { referrer: openerUrl, previous: 'https://cellbridge.test/files' });
    for (const options of [{ ctrlKey: true }, { metaKey: true }, { altKey: true }, { shiftKey: true }, { button: 1 }]) {
        assert.equal(session.click(options).defaultPrevented, false);
    }
    assert.deepEqual(session.saved, []);
    assert.deepEqual(session.navigated, []);
    session.click();
    await setImmediate();
    assert.deepEqual(session.navigated, [openerUrl]);
});

test('Back removes an invalid server link when there is no safe opener', t => {
    const session = openSession(t, { href: '//outside.test/files' });
    assert.equal(session.link.href, undefined);
    assert.deepEqual(session.navigated, []);
});
