import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { Worker } from 'node:worker_threads';
import { assertNoNode, assertSameNode, cleanupAfterTest } from './test-assets.mjs';
import {
    run, paragraph, typography, imported, conflictResponse, openWord, textNode, select, typeText,
    saveShortcut, press, hidePage, plain, mergeable, remote, collaborative, revision, comment,
} from './word.fixture.mjs';

async function openFind(t, text = 'Ab.1 ab.2 AbX3') {
    const fixture = await openWord(t, { data: {
        ...imported, paragraphs: [
            paragraph(0, [run(text, 0)]),
            paragraph(1, [run('Ab.4 ab.5', null)], 'Read-only block'),
            paragraph(2, [run('Ab.6', 0)]),
        ],
    } });
    const { window, byId } = fixture;
    window.HTMLElement.prototype.scrollIntoView = () => {};
    // jsdom lacks Web Workers. Execute the editor's actual Blob script in
    // another thread so a pathological expression cannot stall this test.
    window.Blob = Blob;
    window.URL.createObjectURL = blob => blob;
    window.URL.revokeObjectURL = () => {};
    window.Worker = class {
        constructor(blob) {
            this.thread = new Worker(`
                const { parentPort, workerData } = require('node:worker_threads');
                const self = { postMessage: value => parentPort.postMessage(value) };
                workerData.text().then(source => {
                    eval(source);
                    parentPort.on('message', data => self.onmessage({ data }));
                });
            `, { eval: true, workerData: blob });
            this.thread.on('message', data => this.onmessage({ data }));
            cleanupAfterTest(t, () => this.thread.terminate());
        }
        postMessage(data) { this.thread.postMessage(data); }
        terminate() { this.thread.terminate(); }
    };
    byId('find-toggle').click();
    return {
        ...fixture,
        find(query) {
            byId('find-text').value = query;
            byId('find-text').dispatchEvent(new window.Event('input', { bubbles: true }));
        },
        ready: () => t.waitFor(() => assert.notEqual(byId('find-count').textContent, 'Searching…'), { timeout: 3000 }),
    };
}

test('Find matches case on request and treats patterns and replacement dollars literally by default', async t => {
    const { byId, editor, find } = await openFind(t);
    find('Ab.');
    assert.equal(byId('find-count').textContent, '1 of 5');
    byId('find-match-case').click();
    assert.equal(byId('find-count').textContent, '1 of 3');
    byId('replace-text').value = '$1$$';
    byId('replace-all').click();
    assert.equal(editor.children[0].textContent, '$1$$1 ab.2 AbX3');
    assert.equal(editor.children[1].textContent, 'Ab.4 ab.5');
    assert.equal(editor.children[2].textContent, '$1$$6');
    byId('undo').click();
    assert.equal(editor.children[0].textContent, 'Ab.1 ab.2 AbX3');
    assert.equal(byId('find-count').textContent, '2 of 3');
});

test('Find regular expressions navigate protected text, expand captures per hit and undo each replace action', async t => {
    const { byId, editor, find, ready } = await openFind(t);
    byId('find-regex').click();
    assert.match(byId('find-message').textContent, /Enter a regular expression/);
    find(String.raw`\b(?<word>ab)\.(\d)`);
    assert.equal(byId('replace-all').disabled, true);
    await ready();
    assert.equal(byId('find-count').textContent, '1 of 5');
    byId('find-match-case').click();
    await ready();
    assert.equal(byId('find-count').textContent, '1 of 2');
    byId('replace-text').value = '$2-$$-$<word>-$1';
    byId('replace-one').click();
    await ready();
    assert.equal(editor.children[0].textContent, 'Ab.1 2-$-ab-ab AbX3');
    assert.equal(editor.children[1].querySelector('.find-active').textContent, 'ab.5');
    assert.equal(byId('replace-one').disabled, true);
    assert.equal(byId('replace-all').disabled, true);
    byId('undo').click();
    await ready();
    assert.equal(editor.children[0].textContent, 'Ab.1 ab.2 AbX3');
    byId('find-match-case').click();
    await ready();
    byId('find-prev').click();
    assert.equal(editor.children[2].querySelector('.find-active').textContent, 'Ab.6');
    byId('replace-text').value = '$$1/$2/$&';
    byId('replace-all').click();
    await ready();
    assert.equal(editor.children[0].textContent, '$1/1/Ab.1 $1/2/ab.2 AbX3');
    assert.equal(editor.children[1].textContent, 'Ab.4 ab.5');
    assert.equal(editor.children[2].textContent, '$1/6/Ab.6');
    byId('undo').click();
    await ready();
    assert.equal(editor.children[0].textContent, 'Ab.1 ab.2 AbX3');
    assert.equal(editor.children[2].textContent, 'Ab.6');
});

test('Find rejects invalid, empty, excessive and slow expressions without partial results or stale replacements', async t => {
    const { byId, editor, find, ready } = await openFind(t, 'a'.repeat(2100) + '!');
    byId('find-regex').click();
    for (const [pattern, reason] of [
        ['(', /Invalid/], ['a*', /empty text/], ['Ab|(?=!)', /empty text/],
        ['a'.repeat(257), /256/], ['a', /2,000/], ['(a+)+$', /timed out/],
    ]) {
        find(pattern);
        await ready();
        assert.match(byId('find-message').textContent, reason);
        assert.equal(byId('find-text').getAttribute('aria-invalid'), 'true');
        assert.equal(byId('find-next').disabled, true);
        assert.equal(byId('replace-all').disabled, true);
        assertNoNode(editor.querySelector('.find-match'));
    }
    find('a+');
    await ready();
    assert.equal(byId('find-text').getAttribute('aria-invalid'), 'false');
    byId('replace-text').value = '$&'.repeat(500);
    byId('replace-all').click();
    assert.match(byId('find-message').textContent, /too large/);
    assert.equal(editor.children[0].textContent, 'a'.repeat(2100) + '!');
    assert.equal(editor.children[2].textContent, 'Ab.6');
    find('a');
    byId('find-regex').click();
    find('Ab.6');
    assert.equal(byId('find-count').textContent, '1 of 1');
    assert.equal(editor.querySelector('.find-active').textContent, 'Ab.6');
});

test('Find cancels obsolete searches and keeps literal search available if workers are blocked', async t => {
    const { window, byId, editor, find, ready } = await openFind(t);
    const workers = [];
    window.Worker = class {
        constructor() { workers.push(this); }
        postMessage() {}
        terminate() { this.stopped = true; }
    };
    byId('find-regex').click();
    find('ab');
    await t.waitFor(() => assert.equal(workers.length, 1));
    find('X');
    assert.equal(workers[0].stopped, true);
    await t.waitFor(() => assert.equal(workers.length, 2));
    byId('find-close').click();
    assert.equal(workers[1].stopped, true);
    window.Worker = undefined;
    byId('find-toggle').click();
    await ready();
    assert.match(byId('find-message').textContent, /unavailable/);
    byId('find-regex').click();
    workers[0].onmessage({ data: { matches: [] } });
    assert.equal(byId('find-count').textContent, '1 of 1');
    assert.equal(editor.querySelector('.find-active').textContent, 'X');
});

test('Find updates edited hits and keeps later editable and protected targets after text moves', async t => {
    const data = {
        ...imported,
        paragraphs: [
            paragraph(0, [run('First', 0)]),
            paragraph(1, [run('hit hit', null)], 'Read-only block'),
            paragraph(2, [run('Last hit', 0)]),
        ],
    };
    const fixture = await openWord(t, { data });
    const { window, editor, byId } = fixture;
    const [first, protectedBlock, last] = editor.children;
    window.HTMLElement.prototype.scrollIntoView = () => {};
    byId('find-toggle').click();
    const input = byId('find-text');
    input.value = 'hit';
    input.dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.equal(byId('find-count').textContent, '1 of 3');
    const firstProtectedHit = protectedBlock.querySelector('.find-active');
    assert.equal(firstProtectedHit.textContent, 'hit');
    assert.equal(byId('replace-one').disabled, true);

    await typeText(fixture, textNode(fixture, first, 'First'), 5, ' hit');
    assert.equal(byId('find-count').textContent, '2 of 4');
    assert.equal(first.querySelector('.find-match').textContent, 'hit');
    assertSameNode(protectedBlock.querySelector('.find-active'), firstProtectedHit);

    byId('find-next').click();
    assert.equal(byId('find-count').textContent, '3 of 4');
    assert.equal(protectedBlock.querySelectorAll('.find-match')[1].classList.contains('find-active'), true);
    byId('find-next').click();
    assert.equal(last.querySelector('.find-active').textContent, 'hit');
    assertNoNode(protectedBlock.querySelector('.find-active'));
    byId('replace-text').value = 'updated';
    byId('replace-one').click();
    assert.equal(last.textContent, 'Last updated');
    assert.equal(byId('find-count').textContent, '1 of 3');
    assert.equal(first.querySelector('.find-active').textContent, 'hit');

    byId('find-close').click();
    assertNoNode(editor.querySelector('.find-match'));
    assert.equal(protectedBlock.textContent, 'hit hit');
});

test('the next Ctrl+S uses the revision and source run indexes returned by the first save', async t => {
    const fixture = await openWord(t);
    const { editor, document, saves, status } = fixture;
    const ordinary = editor.firstElementChild;
    const text = textNode(fixture, ordinary, 'Alpha');
    select(fixture, text, 0, text, 2);
    document.querySelector('[data-mark="bold"]').click();
    assert.equal(ordinary.querySelector('strong')?.textContent, 'Al');
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[0].body.paragraphs[0].runs, [
        run('Al', 0, { ...typography, bold: true }), run('pha', 0, typography), run(' Omega', 1),
    ]);

    await typeText(fixture, textNode(fixture, ordinary, ' Omega'), 3, '!');
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.equal(saves.length, 2);
    assert.deepEqual(saves[1], {
        token: 'token-2',
        body: {
            version: 'revision-2',
            paragraphs: [
                paragraph(0, [
                    run('Al', 0, { ...typography, bold: true }), run('pha', 1, typography),
                    run(' Om!ega', 2),
                ]),
                ...imported.paragraphs.slice(1),
            ],
        },
    });
});

test('a selection across a protected neighbor cannot replace it', async t => {
    const fixture = await openWord(t);
    const { window, editor, byId, saves, status } = fixture;
    const [ordinary, protectedBlock, next] = editor.children;
    select(fixture, textNode(fixture, ordinary, 'Alpha'), 2, textNode(fixture, next, 'Next paragraph'), 3);
    const enter = new window.InputEvent('beforeinput', {
        inputType: 'insertParagraph', bubbles: true, cancelable: true,
    });
    editor.dispatchEvent(enter);
    assert.equal(enter.defaultPrevented, true);
    assert.equal(editor.children.length, 3);
    assert.equal(ordinary.textContent, 'Alpha Omega');
    assert.equal(protectedBlock.textContent, 'Preserved table cell');
    assert.equal(next.textContent, 'Next paragraph');
    assert.match(byId('notice-text').textContent, /read-only block/i);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves, []);
});

test('a save conflict leaves the local text visible and blocks another save', async t => {
    const fixture = await openWord(t, { conflict: true });
    const { editor, byId, saves, status, document } = fixture;
    const ordinary = editor.firstElementChild;
    await typeText(fixture, textNode(fixture, ordinary, 'Alpha'), 2, '!');
    await saveShortcut(fixture);
    assert.equal(status(), 'error');
    assert.match(byId('save-status').textContent, /reload/i);
    assert.match(byId('notice-text').textContent, /The document has changed.*copy/i);
    assert.equal(byId('copy-text').hidden, false);
    assert.equal(byId('save').disabled, true);
    assert.equal(ordinary.textContent, 'Al!pha Omega');

    hidePage(fixture);
    document.querySelector('.library-link').click();
    await saveShortcut(fixture);
    assert.equal(saves.length, 1);
    assert.equal(status(), 'error');
});

test('a stale Word save merges disjoint paragraphs once and replaces stale undo history', async t => {
    const retry = Promise.withResolvers();
    const fixture = await openWord(t, {
        data: mergeable, fresh: remote, beforeSave: number => number === 1 ? conflictResponse() : retry.promise,
    });
    const { editor, byId, document, reads, saves, status } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    select(fixture, textNode(fixture, editor, 'First!'), 4, textNode(fixture, editor, 'First!'), 1);
    await saveShortcut(fixture);

    assert.equal(status(), 'saving');
    assert.equal(editor.getAttribute('contenteditable'), 'false');
    assert.equal(reads.length, 2);
    assert.equal(reads[1].cache, 'no-store');
    assert.equal(saves.length, 2);
    assert.deepEqual(saves[1], {
        token: remote.csrfToken,
        body: {
            version: remote.version,
            paragraphs: [paragraph(0, [run('First!', 0)]), remote.paragraphs[1]],
        },
    });

    retry.resolve();
    await setImmediate();
    assert.equal(status(), 'saved');
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assert.equal(editor.firstElementChild.textContent, 'First!');
    assert.equal(editor.lastElementChild.querySelector('strong').textContent, 'Remote second');
    assert.equal(document.getSelection().toString(), 'irs');
    assert.equal(document.getSelection().anchorOffset, 4);
    assert.equal(document.getSelection().focusOffset, 1);
    assert.equal(byId('undo').disabled, true);
    assert.equal(byId('redo').disabled, true);

    await typeText(fixture, textNode(fixture, editor, 'First!'), 6, '?');
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(status(), 'saved');
    assert.equal(editor.textContent, 'First!Remote second');
    await typeText(fixture, textNode(fixture, editor, 'First!'), 6, '.');
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.equal(saves.length, 3);
    assert.equal(saves[2].body.version, 'revision-3');
    assert.equal(saves[2].token, 'token-3');
    assert.deepEqual(saves[2].body.paragraphs[1], remote.paragraphs[1]);
});

const pendingBase = { ...mergeable, presenceScope: collaborative.presenceScope };
const pendingPeer = { ...remote, presenceScope: pendingBase.presenceScope };

async function typeBeforePeerHeartbeat(fixture) {
    await fixture.advance(4500);
    await typeText(fixture, textNode(fixture, fixture.editor, 'First'), 5, '!');
    await fixture.advance(500, pendingPeer.version);
    assert.equal(fixture.reads.length, 1);
    assert.equal(fixture.saves.length, 0);
    assert.match(fixture.document.querySelector('.editor-sync-status').textContent, /An update is pending/);
}

test('Word autosave merges a pending update before its first write', async t => {
    const reading = Promise.withResolvers();
    const fixture = await openWord(t, { data: pendingBase, fresh: () => reading.promise });
    const { editor, document, reads, saves, status } = fixture;
    await typeBeforePeerHeartbeat(fixture);
    const first = textNode(fixture, editor, 'First!');
    select(fixture, first, 4, first, 1);
    await fixture.advance(1000);

    assert.equal(reads.length, 2);
    assert.equal(saves.length, 0);
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    reading.resolve(pendingPeer);
    await setImmediate();

    assert.deepEqual(saves, [{
        token: pendingPeer.csrfToken,
        body: { version: pendingPeer.version, paragraphs: [paragraph(0, [run('First!', 0)]), pendingPeer.paragraphs[1]] },
    }]);
    assert.equal(editor.textContent, 'First!Remote second');
    assert.equal(document.getSelection().anchorOffset, 4);
    assert.equal(document.getSelection().focusOffset, 1);
    assert.equal(status(), 'saved');
    assert.equal(document.querySelector('.editor-sync-status').textContent, '');
});

test('Word autosave keeps a newer heartbeat hint received before the merged write returns', async t => {
    const writing = Promise.withResolvers();
    const layout = { blocks: [{ canInsertNote: true }, {}] };
    const next = {
        ...pendingPeer, layout, version: 'next-peer-update',
        paragraphs: [paragraph(0, [run('First!', 0)]), paragraph(1, [run('Another version', 0)])],
    };
    const fixture = await openWord(t, {
        data: { ...pendingBase, layout }, fresh: [{ ...pendingPeer, layout }, next],
        beforeSave: number => number === 1 ? writing.promise : undefined,
    });
    const { editor, document, saves } = fixture;
    await typeBeforePeerHeartbeat(fixture);
    const notes = document.getElementById('word-note');
    await fixture.advance(1000);
    assert.equal(saves.length, 1);
    await fixture.advance(4000, next.version);
    writing.resolve();
    await setImmediate();
    assert.equal(notes.disabled, true);
    assert.match(document.querySelector('.editor-sync-status').textContent, /An update is pending/);
    await typeText(fixture, textNode(fixture, editor, 'First!'), 6, '?');
    await fixture.advance(1500);
    assert.deepEqual(saves.map(save => save.body.version), [pendingPeer.version, next.version]);
    assert.equal(editor.textContent, 'First!?Another version');
    assert.equal(document.querySelector('.editor-sync-status').textContent, '');
    assert.equal(notes.disabled, false);
});

test('Word autosave keeps typing that arrives during its pending-update read', async t => {
    const reading = Promise.withResolvers();
    const fixture = await openWord(t, { data: pendingBase, fresh: () => reading.promise });
    const { editor, reads, saves, status } = fixture;
    await typeBeforePeerHeartbeat(fixture);
    await fixture.advance(1000);
    assert.equal(reads.length, 2);
    await typeText(fixture, textNode(fixture, editor, 'First!'), 6, '?');
    reading.resolve(pendingPeer);
    await setImmediate();

    assert.equal(status(), 'dirty');
    assert.equal(saves.length, 0);
    assert.equal(editor.textContent, 'First!?Second');
    await fixture.advance(1500);
    assert.equal(reads.length, 3);
    assert.equal(saves.length, 1);
    assert.equal(saves[0].body.version, pendingPeer.version);
    assert.equal(editor.textContent, 'First!?Remote second');
    assert.equal(status(), 'saved');
});

for (const panel of ['paragraph', 'link']) {
    test(`Word resumes a pending-update autosave after closing the ${panel} dialog`, async t => {
        const reading = Promise.withResolvers();
        const fixture = await openWord(t, { data: pendingBase, fresh: [() => reading.promise, pendingPeer] });
        const { byId, editor, reads, saves, status } = fixture;
        await typeBeforePeerHeartbeat(fixture);
        await fixture.advance(1000);
        assert.equal(reads.length, 2);

        byId(panel === 'paragraph' ? 'word-paragraph-settings' : 'word-link').click();
        assert.equal(byId(`${panel}-dialog`).open, true);
        reading.resolve(pendingPeer);
        await setImmediate();
        await fixture.advance(4500);
        assert.equal(saves.length, 0);
        assert.equal(reads.length, 2);
        assert.equal(status(), 'dirty');

        byId(`${panel}-cancel`).click();
        await setImmediate();
        await fixture.advance(1500);
        assert.equal(reads.length, 3);
        assert.deepEqual(saves.map(save => save.body.version), [pendingPeer.version]);
        assert.equal(editor.textContent, 'First!Remote second');
        assert.equal(status(), 'saved');
    });
}

test('a fresh Word read-only grant holds the draft until Save confirms that access has returned', async t => {
    const readOnly = { ...pendingPeer, canWrite: false, canEdit: false, canReview: false };
    const fixture = await openWord(t, { data: pendingBase, fresh: [readOnly, readOnly, pendingPeer] });
    const { byId, editor, reads, saves, status } = fixture;
    await typeBeforePeerHeartbeat(fixture);
    await fixture.advance(1000);

    assert.equal(status(), 'error');
    assert.equal(byId('save').disabled, false);
    assert.match(byId('notice-text').textContent, /Editing access changed.*Use Save when access is restored/);
    assert.equal(editor.textContent, 'First!Second');
    await saveShortcut(fixture);
    assert.equal(reads.length, 3);
    assert.equal(saves.length, 0);

    await saveShortcut(fixture);
    assert.equal(reads.length, 4);
    assert.deepEqual(saves.map(({ body, token }) => [body.version, token]), [[pendingPeer.version, pendingPeer.csrfToken]]);
    assert.equal(editor.textContent, 'First!Remote second');
    assert.equal(status(), 'saved');
});

for (const afterConflict of [false, true]) {
    test(`Word can save after a reconciliation read times out ${afterConflict ? 'following a 409' : 'before its first write'}`, async t => {
        const fixture = await openWord(t, {
            data: pendingBase,
            fresh: [({ signal }) => new Promise((_, reject) => {
                signal.addEventListener('abort', () => reject(signal.reason), { once: true });
            }), pendingPeer],
            beforeSave: number => afterConflict && number === 1 ? conflictResponse() : undefined,
        });
        const { byId, document, editor, reads, saves, status } = fixture;
        const writes = afterConflict ? [pendingBase.version] : [];
        if (afterConflict) {
            await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
            await saveShortcut(fixture);
        } else {
            await typeBeforePeerHeartbeat(fixture);
            await fixture.advance(1000);
        }
        assert.equal(status(), 'saving');
        assert.equal(reads.length, 2);
        assert.deepEqual(saves.map(save => save.body.version), writes);
        document.querySelector('.library-link').click();
        await setImmediate();

        await fixture.advance(10000);
        assert.equal(reads[1].signal.aborted, true);
        assert.equal(status(), 'error');
        assert.equal(byId('save').disabled, false);
        assert.match(byId('notice-text').textContent, /Could not check the latest document.*Use Save/);
        assert.equal(editor.textContent, 'First!Second');
        assert.deepEqual(saves.map(save => save.body.version), writes);

        await saveShortcut(fixture);
        assert.equal(reads.length, 3);
        assert.deepEqual(saves.map(save => save.body.version), [...writes, pendingPeer.version]);
        assert.equal(editor.textContent, 'First!Remote second');
        assert.equal(status(), 'saved');
    });
}

test('Word autosave retries a merged write once from the original baseline after another peer update', async t => {
    const reading = Promise.withResolvers();
    const newest = {
        ...pendingPeer, version: 'later-revision', csrfToken: 'later-token',
        paragraphs: [pendingBase.paragraphs[0], paragraph(1, [run('Later second', 0)])],
    };
    const fixture = await openWord(t, {
        data: pendingBase, fresh: [pendingPeer, () => reading.promise],
        beforeSave: number => number === 1 ? conflictResponse() : undefined,
    });
    const { editor, reads, saves, status } = fixture;
    await typeBeforePeerHeartbeat(fixture);
    await fixture.advance(1000);

    assert.equal(reads.length, 3);
    assert.deepEqual(saves.map(save => save.body.version), [pendingPeer.version]);
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assert.equal(editor.textContent, 'First!Second');
    reading.resolve(newest);
    await setImmediate();

    assert.deepEqual(saves.map(save => save.body.version), [pendingPeer.version, newest.version]);
    assert.equal(saves[1].token, newest.csrfToken);
    assert.deepEqual(saves[1].body.paragraphs, [paragraph(0, [run('First!', 0)]), newest.paragraphs[1]]);
    assert.equal(editor.textContent, 'First!Later second');
    assert.equal(status(), 'saved');
});

test('Word autosave stops after an uncertain merged write', async t => {
    const fixture = await openWord(t, {
        data: pendingBase, fresh: pendingPeer,
        beforeSave: () => Response.json({ error: 'Storage unavailable' }, { status: 503 }),
    });
    const { byId, editor, reads, saves, status } = fixture;
    await typeBeforePeerHeartbeat(fixture);
    await fixture.advance(1000);
    await saveShortcut(fixture);

    assert.equal(reads.length, 2);
    assert.deepEqual(saves.map(save => save.body.version), [pendingPeer.version]);
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assert.equal(editor.textContent, 'First!Second');
    assert.equal(status(), 'error');
    assert.match(byId('notice-text').textContent, /may have saved your changes.*reopen/i);
});

test('Word autosave uses the original version when the pending hint reads back the same revision', async t => {
    const fixture = await openWord(t, { data: pendingBase });
    await typeBeforePeerHeartbeat(fixture);
    await fixture.advance(1000);

    assert.equal(fixture.reads.length, 2);
    assert.deepEqual(fixture.saves.map(save => save.body.version), [pendingBase.version]);
    assert.equal(fixture.status(), 'saved');
});

test('Word autosave reports an overlapping pending edit before writing', async t => {
    const fixture = await openWord(t, {
        data: pendingBase,
        fresh: { ...pendingPeer, paragraphs: [paragraph(0, [run('Peer first', 0)]), pendingPeer.paragraphs[1]] },
    });
    const { byId, editor, reads, saves, status } = fixture;
    await typeBeforePeerHeartbeat(fixture);
    await fixture.advance(1000);

    assert.equal(reads.length, 2);
    assert.equal(saves.length, 0);
    assert.equal(editor.textContent, 'First!Second');
    assert.equal(status(), 'error');
    assert.match(byId('notice-text').textContent, /document has changed.*copy/i);
});

test('a stale Word save merges disjoint highlight and spacing edits', async t => {
    const second = {
        ...paragraph(1, [run('Second', 0, { highlight: 'darkGreen' })]), lineRule: 'atLeast', lineTwips: 480,
    };
    const fixture = await openWord(t, {
        data: mergeable, fresh: { ...remote, paragraphs: [plain.paragraphs[0], second] },
        beforeSave: number => number === 1 ? conflictResponse() : undefined,
    });
    const { byId, editor, saves, status } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    byId('line-spacing').click();
    byId('spacing-double').click();
    byId('text-highlight').click();
    byId('highlight-green').click();
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[1].body.paragraphs, [
        { ...paragraph(0, [run('First', 0, { highlight: 'green' })]), lineSpacing: 2 },
        second,
    ]);
    assert.equal(editor.lastElementChild.style.lineHeight, '24pt');
    assert.equal(editor.lastElementChild.querySelector('[style*="background-color"]').style.backgroundColor, 'rgb(0, 128, 0)');
});

test('a stale Word save rejects overlapping changes to imported spacing', async t => {
    const first = { ...mergeable.paragraphs[0], lineRule: 'exact', lineTwips: 485 };
    for (const [name, updated] of [
        ['rule', { ...first, lineRule: 'atLeast' }],
        ['twips', { ...first, lineTwips: 500 }],
        ['inheritance', mergeable.paragraphs[0]],
    ]) {
        await t.test(name, async t => {
            const fixture = await openWord(t, {
                data: { ...mergeable, paragraphs: [first, mergeable.paragraphs[1]] },
                fresh: { ...remote, paragraphs: [updated, remote.paragraphs[1]] },
                conflict: true,
            });
            const { editor, reads, saves, status } = fixture;
            await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
            await saveShortcut(fixture);
            assert.equal(status(), 'error');
            assert.equal(reads.length, 2);
            assert.equal(saves.length, 1);
            assert.equal(editor.firstElementChild.textContent, 'First!');
            assert.equal(editor.firstElementChild.style.lineHeight, '24.25pt');
        });
    }
});

test('Word reconciles undo of saved spacing when a peer changes another paragraph', async t => {
    const direct = { ...mergeable.paragraphs[0], lineSpacing: 2 };
    const fixture = await openWord(t, {
        data: mergeable, fresh: { ...remote, paragraphs: [direct, remote.paragraphs[1]] },
        beforeSave: number => number === 2 ? conflictResponse() : undefined,
    });
    const { byId, editor, saves, status } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 1);
    byId('line-spacing').click();
    byId('spacing-double').click();
    await saveShortcut(fixture);
    press(fixture, editor, 'z', { ctrlKey: true });
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.equal(saves.length, 3);
    assert.deepEqual(saves[2].body.paragraphs, [
        { ...mergeable.paragraphs[0], lineRule: 'inherit' },
        remote.paragraphs[1],
    ]);
    assert.equal(editor.firstElementChild.style.lineHeight, '');
    assert.equal(editor.lastElementChild.textContent, 'Remote second');
});

test('Word rejects a reconciliation response that drops imported spacing', async t => {
    const first = { ...mergeable.paragraphs[0], lineRule: 'exact', lineTwips: 485 };
    const fixture = await openWord(t, {
        data: { ...mergeable, paragraphs: [first, mergeable.paragraphs[1]] },
        fresh: { ...remote, paragraphs: [first, remote.paragraphs[1]] },
        beforeSave: number => number === 1 ? conflictResponse() : Response.json({
            ...remote, version: 'lost-spacing',
            paragraphs: [paragraph(0, [run('First!', 0)]), remote.paragraphs[1]],
        }),
    });
    const { editor, saves, status } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    await saveShortcut(fixture);
    assert.equal(status(), 'error');
    assert.deepEqual(saves[1].body.paragraphs[0], { ...first, runs: [run('First!', 0)] });
    assert.equal(editor.firstElementChild.style.lineHeight, '24.25pt');
});

test('a stale Word save merges disjoint edits around untouched blank paragraphs', async t => {
    const blanks = [paragraph(1, []), paragraph(3, [])];
    const data = {
        ...mergeable,
        paragraphs: [mergeable.paragraphs[0], blanks[0], paragraph(2, [run('Second', 0)]), blanks[1]],
    };
    const fresh = {
        ...remote,
        paragraphs: [data.paragraphs[0], blanks[0], { ...remote.paragraphs[1], source: 2 }, blanks[1]],
    };
    const fixture = await openWord(t, {
        data, fresh, beforeSave: number => number === 1 ? conflictResponse() : undefined,
    });
    const { editor, reads, saves, status } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    await saveShortcut(fixture);

    assert.equal(status(), 'saved');
    assert.equal(reads.length, 2);
    assert.equal(saves.length, 2);
    assert.deepEqual(saves[1].body.paragraphs, [paragraph(0, [run('First!', 0)]), ...fresh.paragraphs.slice(1)]);
    assert.deepEqual([...editor.children].map(block => block.textContent), ['First!', '', 'Remote second', '']);
});

test('a stale Word save refuses to reconcile an edited occurrence of repeated text', async t => {
    const repeated = paragraph(2, [run('First', 0)]);
    const data = { ...mergeable, paragraphs: [...mergeable.paragraphs, repeated] };
    const fresh = { ...remote, paragraphs: [...remote.paragraphs, repeated] };
    const fixture = await openWord(t, {
        data, fresh, beforeSave: number => number === 1 ? conflictResponse() : undefined,
    });
    const { editor, byId, reads, saves, status } = fixture;
    await typeText(fixture, textNode(fixture, editor.firstElementChild, 'First'), 5, '!');
    await saveShortcut(fixture);

    assert.equal(status(), 'error');
    assert.equal(reads.length, 2);
    assert.equal(saves.length, 1);
    assert.deepEqual([...editor.children].map(block => block.textContent), ['First!', 'Second', 'First']);
    assert.equal(byId('save').disabled, true);
});

test('a stale Word save rejects an unsafe fresh document', async t => {
    const cases = [
        ['overlapping text edit', { paragraphs: [paragraph(0, [run('Remote first', 0)]), remote.paragraphs[1]] }],
        ['overlapping formatting edit', { paragraphs: [paragraph(0, [run('First', 0, { bold: true })]), remote.paragraphs[1]] }],
        ['overlapping highlight edit', { paragraphs: [paragraph(0, [run('First', 0, { highlight: 'yellow' })]), remote.paragraphs[1]] }],
        ['overlapping link edit', { paragraphs: [paragraph(0, [run('First', 0, { link: 'https://example.test' })]), remote.paragraphs[1]] }],
        ['overlapping script edit', { paragraphs: [paragraph(0, [run('First', 0, { verticalAlign: 'subscript' })]), remote.paragraphs[1]] }],
        ['overlapping spacing edit', { paragraphs: [{ ...plain.paragraphs[0], lineSpacing: 2 }, remote.paragraphs[1]] }],
        ['inserted paragraph', { paragraphs: [...remote.paragraphs, paragraph(2, [run('Inserted', 0)])] }],
        ['moved paragraph', { paragraphs: [paragraph(0, [run('Second', 0)]), paragraph(1, [run('First', 0)])] }],
        ['ambiguous duplicate', { paragraphs: [remote.paragraphs[0], paragraph(1, [run('First', 0)])] }],
        ['protected block change', { paragraphs: [remote.paragraphs[0], paragraph(1, [run('Second', 0)], 'Protected')] }],
        ['comment change', { comments: [comment('comment-1', 1, 'Note', 0, 6)] }],
        ['revision change', { revisions: [revision('revision-1', 1, 'insert', 'Remote', 0)] }],
        ['missing scope', { mergeScope: undefined }],
        ['different scope', { mergeScope: 'another-generation' }],
        ['changed review authority', { canReview: false }],
        ['read-only authority', { canEdit: false }],
        ['Track Changes enabled', { trackChanges: true }],
        ['unchanged version', { version: mergeable.version }],
    ];
    for (const [name, change] of cases) {
        await t.test(name, async t => {
            const fixture = await openWord(t, { data: mergeable, conflict: true, fresh: { ...remote, ...change } });
            const { editor, byId, reads, saves, status } = fixture;
            await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
            await saveShortcut(fixture);
            assert.equal(status(), 'error');
            assert.equal(reads.length, 2);
            assert.equal(saves.length, 1);
            assert.equal(editor.textContent, 'First!Second');
            assert.equal(byId('save').disabled, true);
        });
    }
});

test('a stale Word save refuses to reconcile a locally inserted paragraph', async t => {
    const fixture = await openWord(t, { data: mergeable, conflict: true, fresh: remote });
    const { editor, reads, saves, status } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 3);
    press(fixture, editor, 'Enter');
    assert.equal(editor.children.length, 3);
    await saveShortcut(fixture);
    assert.equal(status(), 'error');
    assert.equal(reads.length, 2);
    assert.equal(saves.length, 1);
    assert.equal(editor.children.length, 3);
});

test('a local edit during the fresh read blocks Word reconciliation', async t => {
    const reading = Promise.withResolvers();
    const fixture = await openWord(t, { data: mergeable, conflict: true, fresh: () => reading.promise });
    const { editor, reads, saves, status } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    await saveShortcut(fixture);
    assert.equal(reads.length, 2);
    await typeText(fixture, textNode(fixture, editor, 'Second'), 6, '?');
    reading.resolve(remote);
    await setImmediate();

    assert.equal(status(), 'error');
    assert.equal(saves.length, 1);
    assert.equal(editor.textContent, 'First!Second?');
});

test('Word reconciliation stops after one retry, including when its outcome is uncertain', async t => {
    for (const response of [conflictResponse, () => Response.json({}, { status: 503 })]) {
        const fixture = await openWord(t, {
            data: mergeable, fresh: remote, beforeSave: number => number === 1 ? conflictResponse() : response(),
        });
        const { editor, byId, reads, saves, status } = fixture;
        await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
        await saveShortcut(fixture);
        assert.equal(status(), 'error');
        assert.equal(editor.getAttribute('contenteditable'), 'true');
        assert.equal(editor.textContent, 'First!Second');
        assert.equal(byId('save').disabled, true);
        await saveShortcut(fixture);
        assert.equal(reads.length, 2);
        assert.equal(saves.length, 2);
    }
});

test('a 503 during autosave keeps newer Word edits and blocks Back and Save', async t => {
    const pending = Promise.withResolvers();
    const fixture = await openWord(t, { data: mergeable, fresh: remote, beforeSave: () => pending.promise });
    const { editor, byId, reads, saves, document, status } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    hidePage(fixture);
    await setImmediate();
    assert.equal(status(), 'saving');
    await typeText(fixture, textNode(fixture, editor, 'Second'), 6, '?');
    const back = document.querySelector('.library-link');
    back.click();
    pending.resolve(Response.json({ error: 'Storage unavailable' }, { status: 503 }));
    await setImmediate();

    assert.equal(status(), 'error');
    assert.equal(byId('save').disabled, true);
    assert.equal(byId('copy-text').hidden, false);
    assert.match(byId('notice-text').textContent, /Copy your edits.*reopen/i);
    assert.match(editor.textContent, /First!Second\?/);
    hidePage(fixture);
    back.click();
    await saveShortcut(fixture);
    assert.equal(reads.length, 1);
    assert.equal(saves.length, 1);
});
