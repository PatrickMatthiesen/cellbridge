import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const documentId = '19e24826-d120-4747-9e4b-c67676760c17';
const apiUrl = `/custom/documents/${documentId}`;
const markup = (await readFile(new URL('Word.html', assets), 'utf8'))
    .replaceAll('{{documentId}}', documentId)
    .replaceAll('{{apiUrl}}', apiUrl)
    .replaceAll('{{libraryUrl}}', '/custom/library')
    .replaceAll('{{assets}}', '/custom/assets/v1');
const sessionScript = await readFile(new URL('editor-session.js', assets), 'utf8');
// jsdom does not execute module scripts. Bundle the same entry point in memory.
const { outputFiles: [script] } = await build({
    entryPoints: [fileURLToPath(new URL('word.js', assets))],
    bundle: true,
    format: 'iife',
    write: false,
});
const run = (text, sourceRun, formatting = {}) => ({
    text, sourceRun, bold: false, italic: false, underline: false, strike: false,
    font: null, size: null, color: null, ...formatting,
});
const paragraph = (source, runs, readOnlyReason = null) => ({
    source, runs, readOnly: readOnlyReason !== null, readOnlyReason,
    style: 'normal', align: 'left', list: null,
});
const typography = { font: 'Calibri', size: 14, color: '#315b87' };
const imported = {
    name: 'Imported.docx',
    canEdit: true,
    csrfToken: 'token-1',
    version: 'revision-1',
    paragraphs: [
        paragraph(0, [run('Alpha', 0, typography), run(' Omega', 1)]),
        paragraph(1, [run('Preserved table cell', null)], 'Open this document in Word to edit the table.'),
        paragraph(2, [run('Next paragraph', 0)]),
    ],
};

const conflictResponse = () => Response.json({ error: 'The document has changed.' }, { status: 409 });

async function openWord(t, { conflict = false, data = imported, beforeSave, reviewResponse, referrer, fresh, peerCanWrite } = {}) {
    const { window } = new JSDOM(markup, {
        url: `https://cellbridge.test/custom/edit/${documentId}`,
        referrer,
        runScripts: 'outside-only',
    });
    t.after(() => window.close());
    const { document } = window;
    const saves = [];
    const reads = [];
    const presence = [];
    let current = data;
    let peerVersion;
    let online = true;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    if (data.presenceScope) {
        t.mock.timers.enable({ apis: ['setTimeout', 'setInterval'] });
        Object.defineProperty(document, 'visibilityState', { value: 'visible', configurable: true });
    }
    window.matchMedia = () => ({ matches: false });
    window.ResizeObserver = class { observe() {} };
    window.TextEncoder = TextEncoder;
    window.Range.prototype.getBoundingClientRect = () => new window.DOMRect();
    window.Range.prototype.getClientRects = () => [];
    window.fetch = async (url, options) => {
        if (url === new URL(`${apiUrl}/presence`, window.location.href).href) {
            presence.push(options);
            return Response.json({
                version: peerVersion ?? current.version, canWrite: peerCanWrite ?? current.canEdit, collaborators: [],
            });
        }
        assert.equal(url, apiUrl);
        if (options.method === undefined) {
            reads.push(options);
            if (reads.length === 2 && fresh) current = typeof fresh === 'function' ? await fresh() : fresh;
            return Response.json(current);
        }
        assert.equal(options.method, 'POST');
        const body = JSON.parse(options.body);
        saves.push({ body, token: options.headers['X-CellBridge-CSRF'] });
        const response = await beforeSave?.(saves.length);
        if (response) return response;
        if (conflict) return conflictResponse();
        const revision = saves.length + 1;
        let update;
        if (body.review) {
            assert.ok(reviewResponse, 'Unexpected review request');
            update = await reviewResponse(body.review, current);
        } else {
            update = {
                paragraphs: body.paragraphs.map((block, source) => block.readOnly ? block : {
                    ...block, source, runs: block.runs.map((entry, sourceRun) => ({ ...entry, sourceRun })),
                }),
            };
        }
        current = {
            ...current,
            ...update,
            version: `revision-${revision}`,
            csrfToken: `token-${revision}`,
        };
        return Response.json(current);
    };

    window.eval(sessionScript);
    window.eval(script.text);
    await setImmediate();
    const byId = id => document.getElementById(id);
    const status = () => byId('save-status').dataset.state;
    if (data.canEdit) assert.equal(status(), 'saved', byId('notice-text').textContent);
    const editor = document.querySelector('#editor [role="textbox"]');
    assert.ok(editor);
    return {
        window, document, byId, editor, reads, saves, status, presence,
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
    };
}

function textNode({ document, window }, block, text) {
    const nodes = document.createTreeWalker(block, window.NodeFilter.SHOW_TEXT);
    while (nodes.nextNode()) {
        if (nodes.currentNode.data === text) return nodes.currentNode;
    }
    assert.fail(`Missing text node ${JSON.stringify(text)} in ${JSON.stringify(block.textContent)}`);
}

function select({ document, window, editor }, start, from, end = start, to = from) {
    editor.focus();
    document.getSelection().setBaseAndExtent(start, from, end, to);
    document.dispatchEvent(new window.Event('selectionchange'));
}

async function typeText(fixture, node, offset, text) {
    const { window, document, editor } = fixture;
    const input = { inputType: 'insertText', data: text, bubbles: true };
    select(fixture, node, offset);
    if (editor.dispatchEvent(new window.InputEvent('beforeinput', { ...input, cancelable: true }))) {
        // jsdom does not perform the browser's default contenteditable mutation.
        node.insertData(offset, text);
        document.getSelection().collapse(node, offset + text.length);
        editor.dispatchEvent(new window.InputEvent('input', input));
    }
    await setImmediate();
}

async function saveShortcut({ window, editor }) {
    const event = new window.KeyboardEvent('keydown', {
        key: 's', ctrlKey: true, bubbles: true, cancelable: true,
    });
    editor.dispatchEvent(event);
    assert.equal(event.defaultPrevented, true);
    await setImmediate();
}

function press({ window }, target, key, modifiers = {}) {
    const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers });
    target.dispatchEvent(event);
    assert.ok(event.defaultPrevented, key);
}

function change({ window }, select, value) {
    select.value = value;
    select.dispatchEvent(new window.Event('change', { bubbles: true }));
}

function hidePage({ document, window }) {
    Object.defineProperty(document, 'visibilityState', { value: 'hidden' });
    document.dispatchEvent(new window.Event('visibilitychange'));
}

const plain = {
    ...imported,
    paragraphs: [paragraph(0, [run('First', 0)]), paragraph(1, [run('Second', 0)])],
};

const reviewable = { ...plain, canReview: true, trackChanges: false, revisions: [], comments: [] };
const mergeable = { ...reviewable, mergeScope: 'same-document-generation' };
const remote = {
    ...mergeable,
    version: 'remote-revision',
    csrfToken: 'remote-token',
    paragraphs: [mergeable.paragraphs[0], paragraph(1, [run('Remote second', 0, { bold: true })])],
};
const collaborative = { ...reviewable, presenceScope: 'word-document-generation' };
const peerRevision = {
    ...collaborative,
    name: 'Updated.docx',
    version: 'peer-revision',
    csrfToken: 'peer-token',
    paragraphs: [
        paragraph(0, [run('Remote first paragraph', 0)]),
        paragraph(1, [run('Inserted paragraph', 0)]),
        paragraph(2, collaborative.paragraphs[1].runs),
    ],
};

test('a clean peer refresh preserves Word selection, focus and scroll and resets undo history', async t => {
    const fixture = await openWord(t, { data: collaborative, fresh: peerRevision });
    const { editor, document, byId, reads, saves, status, presence } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    await saveShortcut(fixture);
    assert.equal(byId('undo').disabled, false);

    const second = textNode(fixture, editor, 'Second');
    select(fixture, second, 5, second, 1);
    document.documentElement.scrollTop = 100;
    byId('review-content').scrollTop = 32;
    await fixture.advance(5000, peerRevision.version);

    assert.equal(presence.at(-1)?.method, 'POST');
    assert.equal(presence.at(-1)?.headers['X-CellBridge-CSRF'], 'token-2');
    assert.equal(reads.length, 2);
    assert.equal(reads[1].cache, 'no-store');
    assert.ok(reads[1].signal instanceof fixture.window.AbortSignal);
    assert.equal(editor.textContent, 'Remote first paragraphInserted paragraphSecond');
    assert.equal(byId('document-name').textContent, peerRevision.name);
    assert.equal(byId('review-mode').value, 'editing');
    assert.equal(status(), 'saved');
    assert.equal(byId('undo').disabled, true);
    assert.equal(byId('redo').disabled, true);
    assert.equal(document.activeElement, editor);
    const selection = document.getSelection();
    const refreshedSecond = textNode(fixture, editor, 'Second');
    assert.equal(selection.anchorNode, refreshedSecond);
    assert.equal(selection.anchorOffset, 5);
    assert.equal(selection.focusNode, refreshedSecond);
    assert.equal(selection.focusOffset, 1);
    assert.equal(document.documentElement.scrollTop, 100);
    assert.equal(byId('review-content').scrollTop, 32);
    assert.equal(saves.length, 1);

    await typeText(fixture, refreshedSecond, 6, '!');
    await saveShortcut(fixture);
    assert.equal(saves[1].body.version, peerRevision.version);
    assert.equal(saves[1].token, peerRevision.csrfToken);
});

test('a peer refresh restores a backward native selection inside a moved protected table preview', async t => {
    const data = { ...imported, presenceScope: collaborative.presenceScope };
    const table = data.paragraphs[1];
    const fresh = {
        ...data,
        version: peerRevision.version,
        paragraphs: [
            peerRevision.paragraphs[0], peerRevision.paragraphs[1],
            { ...table, source: 2, runs: [run('Preserved ', null, { bold: true }), run('table cell', null)] },
            { ...data.paragraphs[2], source: 3 },
        ],
    };
    const fixture = await openWord(t, { data, fresh });
    const { editor, document, window, reads } = fixture;
    const editable = textNode(fixture, editor, 'Alpha');
    select(fixture, editable, 0, editable, 5);
    const originalPreview = editor.children[1];
    originalPreview.focus();
    const original = textNode(fixture, originalPreview, 'Preserved table cell');
    document.getSelection().setBaseAndExtent(original, 15, original, 2);
    document.dispatchEvent(new window.Event('selectionchange'));
    assert.equal(document.getSelection().toString(), 'eserved table');
    const copy = () => new window.Event('copy', { cancelable: true, bubbles: true });
    assert.equal(originalPreview.dispatchEvent(copy()), true);

    await fixture.advance(5000, fresh.version);
    document.dispatchEvent(new window.Event('selectionchange'));

    assert.equal(reads.length, 2);
    assert.equal(original.isConnected, false);
    const preview = editor.children[2];
    assert.equal(document.activeElement, preview);
    const selection = document.getSelection();
    assert.equal(selection.toString(), 'eserved table');
    assert.equal(selection.anchorNode, textNode(fixture, preview, 'table cell'));
    assert.equal(selection.anchorOffset, 5);
    assert.equal(selection.focusNode, textNode(fixture, preview, 'Preserved '));
    assert.equal(selection.focusOffset, 2);
    assert.equal(preview.dispatchEvent(copy()), true);
});

test('a peer refresh clears a protected preview selection when its match is missing or ambiguous', async t => {
    const data = { ...imported, presenceScope: collaborative.presenceScope };
    const table = data.paragraphs[1];
    for (const [kind, paragraphs] of [
        ['changed text', [data.paragraphs[0], { ...table, runs: [run('Changed table cell', null)] }]],
        ['duplicate preview', [data.paragraphs[0], table, { ...table, source: 2 }]],
        ['editable replacement', [data.paragraphs[0], paragraph(1, [run('Preserved table cell', 0)])]],
        ['only unrelated protected text remains', [{ ...table, runs: [run('Other table', null)] }]],
    ]) {
        await t.test(kind, async t => {
            const fresh = { ...data, version: peerRevision.version, paragraphs };
            const fixture = await openWord(t, { data, fresh });
            const { editor, document, reads } = fixture;
            const editable = textNode(fixture, editor, 'Alpha');
            select(fixture, editable, 0, editable, 5);
            const preview = editor.children[1];
            preview.focus();
            const original = textNode(fixture, preview, 'Preserved table cell');
            document.getSelection().setBaseAndExtent(original, 2, original, 15);

            await fixture.advance(5000, fresh.version);

            assert.equal(reads.length, 2);
            assert.equal(original.isConnected, false);
            assert.equal(document.getSelection().toString(), '');
        });
    }
});

test('the first heartbeat refreshes a Word write grant at the same version', async t => {
    const data = { ...collaborative, canWrite: false, canEdit: false, canReview: false };
    const fresh = { ...collaborative, canWrite: true };
    const fixture = await openWord(t, { data, fresh, peerCanWrite: true });
    const { byId, editor, reads } = fixture;

    assert.equal(reads.length, 2);
    const mode = byId('review-mode');
    assert.equal(mode.options[0].disabled, false);
    change(fixture, mode, 'editing');
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    await fixture.advance(5000);
    assert.equal(reads.length, 2);
});

test('a peer version change leaves dirty Word text unsaved and visible', async t => {
    const fixture = await openWord(t, { data: collaborative, fresh: peerRevision });
    await fixture.advance(4500);
    const { editor, reads, saves, status, presence } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    await fixture.advance(500, peerRevision.version);

    assert.ok(presence.length > 0);
    assert.equal(reads.length, 1);
    assert.equal(saves.length, 0);
    assert.equal(editor.textContent, 'First!Second');
    assert.equal(status(), 'dirty');
});

test('a peer refresh in flight preserves a Word edit or review draft', async t => {
    for (const kind of ['typing', 'review']) {
        await t.test(kind, async t => {
            const reading = Promise.withResolvers();
            const fixture = await openWord(t, { data: collaborative, fresh: () => reading.promise });
            const { editor, byId, reads, saves, status, document, window } = fixture;
            if (kind === 'review') change(fixture, byId('review-mode'), 'suggesting');
            await fixture.advance(5000, peerRevision.version);
            assert.equal(reads.length, 2);
            if (kind === 'typing') {
                await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
            } else {
                editor.firstElementChild.dispatchEvent(new window.MouseEvent('click', { bubbles: true }));
                draftText(fixture, 'First suggestion');
            }
            reading.resolve(peerRevision);
            await setImmediate();

            assert.equal(saves.length, 0);
            assert.equal(status(), 'dirty');
            if (kind === 'typing') {
                assert.equal(editor.textContent, 'First!Second');
            } else {
                assert.equal(byId('review-mode').value, 'suggesting');
                assert.equal(byId('review-text').value, 'First suggestion');
                assert.equal(document.activeElement, byId('review-text'));
                assert.equal(editor.firstElementChild.textContent, 'First');

                byId('review-cancel').click();
                await fixture.advance(5000);
                assert.equal(reads.length, 3);
                assert.equal(editor.firstElementChild.textContent, 'Remote first paragraph');
                assert.equal(byId('review-mode').value, 'suggesting');
                assert.equal(saves.length, 0);
            }
        });
    }
});

function revision(id, source, kind, text, start, length = text.length) {
    return { id: `${kind}:${id}`, source, kind, text, author: 'Avery', date: null, start, length, canReview: true };
}

function comment(id, source, text, start, length, parentId = null) {
    return { id, source, parentId, text, author: 'Morgan', date: null, resolved: false, start, length, canReview: true };
}

function reviewItem({ byId }, kind, id) {
    const panel = byId('review-panel');
    if (panel.hidden) byId('review-toggle').click();
    assert.equal(panel.hidden, false);
    const item = panel.querySelector(`[data-${kind}-id="${id}"]`);
    assert.ok(item, `Missing ${kind} ${id}`);
    return item;
}

function reviewAction(fixture, category, id, action) {
    const button = reviewItem(fixture, category, id).querySelector(`[data-review-action="${action}"]`);
    assert.ok(button, `Missing ${action} for ${category} ${id}`);
    assert.equal(button.disabled, false);
    button.click();
}

function draftText({ byId, window }, value) {
    const field = byId('review-text');
    assert.equal(field.closest('form').hidden, false);
    field.value = value;
    field.dispatchEvent(new window.Event('input', { bubbles: true }));
}

async function submitReview({ byId }) {
    const submit = byId('review-submit');
    assert.equal(submit.disabled, false);
    submit.click();
    await setImmediate();
}

function assertReviewSave({ saves }, number, review) {
    assert.deepEqual(saves[number - 1], {
        token: `token-${number}`,
        body: { version: `revision-${number}`, review },
    });
}

test('switching modes and submitting a comment leave a held offline edit for Save', async t => {
    const presenceScope = collaborative.presenceScope;
    const fixture = await openWord(t, {
        data: { ...mergeable, presenceScope },
        fresh: { ...remote, presenceScope },
        beforeSave: number => number === 1 ? conflictResponse() : undefined,
    });
    const { editor, byId, saves, status, document } = fixture;
    fixture.connection(false);
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    fixture.connection(true, remote.version);
    await setImmediate();
    assert.match(document.querySelector('.editor-sync-status').textContent, /Use Save to reconcile your edits/);

    const mode = byId('review-mode');
    assert.equal(mode.disabled, false);
    change(fixture, mode, 'viewing');
    await setImmediate();
    assert.equal(mode.value, 'editing');
    assert.deepEqual(saves, []);

    byId('add-comment').click();
    draftText(fixture, 'Check this paragraph');
    await submitReview(fixture);
    assert.deepEqual(saves, []);
    assert.equal(byId('review-text').value, 'Check this paragraph');
    assert.equal(byId('review-form').hidden, false);
    assert.equal(editor.firstElementChild.textContent, 'First!');

    byId('review-cancel').click();
    const save = byId('save');
    assert.equal(save.disabled, false);
    save.click();
    await setImmediate();
    assert.deepEqual(saves.map(({ body }) => body.version), [mergeable.version, remote.version]);
    assert.equal(editor.firstElementChild.textContent, 'First!');
    assert.equal(editor.lastElementChild.textContent, 'Remote second');
    assert.equal(status(), 'saved');
});

for (const delay of ['409 response', 'reconciliation GET']) {
    test(`Word holds an offline draft after a delayed autosave ${delay}`, async t => {
        const pending = Promise.withResolvers();
        const delayedRead = delay === 'reconciliation GET';
        const third = paragraph(2, [run('Third', 0)]);
        const data = { ...mergeable, presenceScope: collaborative.presenceScope, paragraphs: [...mergeable.paragraphs, third] };
        const fresh = { ...data, version: remote.version, csrfToken: remote.csrfToken,
            paragraphs: [...data.paragraphs.slice(0, 2), paragraph(2, [run('Peer third', 0)])] };
        const fixture = await openWord(t, {
            data,
            fresh: delayedRead ? () => pending.promise : fresh,
            beforeSave: number => {
                if (number === 1 && !delayedRead) return pending.promise;
                if (number <= 2) return conflictResponse();
            },
        });
        const { editor, byId, document, reads, saves, status } = fixture;
        const readCount = delayedRead ? 2 : 1;
        const save = byId('save');
        const syncStatus = document.querySelector('.editor-sync-status');
        const localParagraphs = [paragraph(0, [run('First!', 0)]), paragraph(1, [run('Second?', 0)])];

        await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
        await fixture.advance(1500);
        const autosave = {
            token: data.csrfToken,
            body: { version: data.version, paragraphs: [localParagraphs[0], data.paragraphs[1], third] },
        };
        assert.deepEqual(saves, [autosave]);
        assert.equal(reads.length, readCount);
        assert.equal(status(), 'saving');

        fixture.connection(false);
        await typeText(fixture, textNode(fixture, editor, 'Second'), 6, '?');
        fixture.connection(true, fresh.version);
        await setImmediate();
        assert.match(syncStatus.textContent, /Use Save to reconcile your edits/);
        assert.equal(reads.length, readCount);
        assert.deepEqual(saves, [autosave]);

        pending.resolve(delayedRead ? fresh : conflictResponse());
        await setImmediate();
        await fixture.advance(1500);

        assert.deepEqual(saves, [autosave]);
        assert.equal(reads.length, readCount);
        assert.equal(editor.textContent, 'First!Second?Third');
        assert.equal(status(), 'dirty');
        assert.match(syncStatus.textContent, /Use Save to reconcile your edits/);
        assert.equal(save.disabled, false);

        save.click();
        await setImmediate();

        assert.deepEqual(saves, [autosave, {
            token: data.csrfToken,
            body: { version: data.version, paragraphs: [...localParagraphs, third] },
        }, {
            token: fresh.csrfToken,
            body: { version: fresh.version, paragraphs: [...localParagraphs, fresh.paragraphs[2]] },
        }]);
        assert.equal(reads.length, readCount + 1);
        assert.equal(editor.textContent, 'First!Second?Peer third');
        assert.equal(status(), 'saved');
        assert.doesNotMatch(syncStatus.textContent, /Use Save to reconcile your edits/);
    });
}

test('Track Changes requires Suggesting and leaves drafts unsaved until Submit', async t => {
    const fixture = await openWord(t, {
        data: { ...reviewable, canEdit: false, trackChanges: true },
        reviewResponse: () => ({
            paragraphs: [paragraph(0, [run('First', 0), run(' revised', 1)], 'Contains tracked changes.'), plain.paragraphs[1]],
            revisions: [revision('27', 0, 'insert', ' revised', 5)],
        }),
    });
    const { byId, editor, document, saves } = fixture;
    const mode = byId('review-mode');
    assert.equal(mode.value, 'suggesting');
    assert.equal(mode.querySelector('option[value="editing"]').disabled, true);
    assert.equal(editor.getAttribute('contenteditable'), 'false');

    editor.firstElementChild.click();
    assert.equal(byId('review-text').value, 'First');
    draftText(fixture, 'Abandoned proposal');
    editor.lastElementChild.click();
    assert.equal(document.querySelectorAll('#review-text').length, 1);
    assert.equal(byId('review-text').value, 'Abandoned proposal');
    hidePage(fixture);
    await setImmediate();
    assert.deepEqual(saves, []);
    byId('review-cancel').click();
    assert.equal(byId('review-text').closest('form').hidden, true);
    assert.equal(editor.firstElementChild.textContent, 'First');

    editor.firstElementChild.click();
    draftText(fixture, 'First revised');
    await submitReview(fixture);
    assert.equal(saves.length, 1);
    assertReviewSave(fixture, 1, { kind: 'suggest', source: 0, text: 'First revised' });
    assert.equal(editor.firstElementChild.textContent, 'First revised');
    assert.equal(editor.querySelector('.revision-insert').textContent, ' revised');
    assert.equal(byId('review-text').closest('form').hidden, true);
    editor.firstElementChild.click();
    assert.equal(byId('review-text').closest('form').hidden, true);
});

test('review marks use UTF-16 offsets and accept, reject, and edit their own revisions', async t => {
    const inserted = revision('12', 0, 'insert', 'new', 6);
    const deleted = revision('13', 0, 'delete', 'old', 10, 0);
    const reviewed = text => paragraph(0, [run('One😀 ', 0), run(text, 1), run(' ', 2)], 'Contains tracked changes.');
    const fixture = await openWord(t, {
        data: { ...reviewable, paragraphs: [reviewed('new')], revisions: [inserted, deleted] },
        reviewResponse: ({ kind }) => {
            if (kind === 'editInsertion') return {
                paragraphs: [reviewed('NEW')], revisions: [{ ...inserted, text: 'NEW' }, deleted],
            };
            if (kind === 'accept') return { paragraphs: [reviewed('NEW')], revisions: [deleted] };
            assert.equal(kind, 'reject');
            return { paragraphs: [paragraph(0, [run('One😀 NEW old', 0)])], revisions: [] };
        },
    });
    const { byId, editor, saves } = fixture;
    const insertion = editor.querySelector(`[data-revision-id="${inserted.id}"].revision-insert`);
    assert.equal(insertion?.textContent, 'new');
    assert.equal(editor.querySelector(`[data-revision-id="${deleted.id}"].revision-delete`)?.textContent, 'old');
    assert.equal(editor.firstElementChild.textContent, 'One😀 new old');
    insertion.click();
    assert.equal(byId('review-panel').hidden, false);
    assert.match(reviewItem(fixture, 'revision', inserted.id).textContent, /Avery/);
    change(fixture, byId('review-mode'), 'viewing');
    assert.equal(editor.getAttribute('contenteditable'), 'false');
    assert.equal(editor.firstElementChild.textContent, 'One😀 new ');
    assert.equal(editor.querySelector('[data-revision-id]'), null);
    assert.equal(reviewItem(fixture, 'revision', inserted.id).querySelector('[data-review-action]'), null);
    change(fixture, byId('review-mode'), 'editing');
    reviewAction(fixture, 'revision', inserted.id, 'editInsertion');
    assert.equal(byId('review-text').value, 'new');
    draftText(fixture, 'NEW');
    await submitReview(fixture);
    assertReviewSave(fixture, 1, { kind: 'editInsertion', id: inserted.id, source: 0, text: 'NEW' });
    assert.equal(editor.querySelector('.revision-insert')?.textContent, 'NEW');

    reviewAction(fixture, 'revision', inserted.id, 'accept');
    await setImmediate();
    assertReviewSave(fixture, 2, { kind: 'accept', id: inserted.id, source: 0 });
    assert.equal(editor.querySelector(`[data-revision-id="${inserted.id}"]`), null);
    assert.equal(editor.querySelector(`[data-revision-id="${deleted.id}"]`)?.textContent, 'old');

    reviewAction(fixture, 'revision', deleted.id, 'reject');
    await setImmediate();
    assertReviewSave(fixture, 3, { kind: 'reject', id: deleted.id, source: 0 });
    assert.equal(editor.querySelector('[data-revision-id]'), null);
    assert.equal(editor.firstElementChild.textContent, 'One😀 NEW old');
    assert.equal(saves.length, 3);
});

test('tracked paragraph marks include an empty line and stay distinct from adjacent inserted runs', async t => {
    const reviewed = (source, runs) => paragraph(source, runs, 'Contains tracked changes.');
    const firstBreak = revision('30', 1, 'paragraphInsert', '¶', 5, 0);
    const emptyBreak = revision('31', 2, 'paragraphInsert', '¶', 0, 0);
    const adjacent = [revision('32', 3, 'insert', 'One', 0), revision('33', 3, 'insert', 'Two', 3)];
    const opening = paragraph(0, [run('Opening', 0)]);
    const keptBreak = paragraph(1, [run('First', 0)]);
    const trackedBreak = reviewed(1, keptBreak.runs);
    const insertedRuns = [run('One', 0), run('Two', 1)];
    const fixture = await openWord(t, {
        data: {
            ...reviewable,
            paragraphs: [opening, trackedBreak, reviewed(2, []), reviewed(3, insertedRuns)],
            revisions: [firstBreak, emptyBreak, ...adjacent],
        },
        reviewResponse: ({ kind }) => {
            const first = kind === 'accept' ? keptBreak : trackedBreak;
            const runs = adjacent.map(item => ({ ...item, source: 2 }));
            return {
                paragraphs: [opening, first, reviewed(2, insertedRuns)],
                revisions: kind === 'accept' ? runs : [firstBreak, ...runs],
            };
        },
    });
    const { editor, saves } = fixture;
    const markers = block => [...block.querySelectorAll('[data-revision-id]')]
        .map(marker => [marker.dataset.revisionId, marker.textContent]);
    const inserts = adjacent.map(item => [item.id, item.text]);
    assert.deepEqual([...editor.children].map(markers), [
        [], [[firstBreak.id, '¶']], [[emptyBreak.id, '¶']], inserts,
    ]);
    assert.equal(editor.children[1].textContent, 'First¶');
    reviewAction(fixture, 'revision', emptyBreak.id, 'reject');
    await setImmediate();
    assertReviewSave(fixture, 1, { kind: 'reject', id: emptyBreak.id, source: 2 });
    assert.deepEqual([...editor.children].map(markers), [[], [[firstBreak.id, '¶']], inserts]);
    reviewAction(fixture, 'revision', firstBreak.id, 'accept');
    await setImmediate();
    assertReviewSave(fixture, 2, { kind: 'accept', id: firstBreak.id, source: 1 });
    assert.deepEqual([...editor.children].map(markers), [[], [], inserts]);
    assert.equal(editor.children[1].textContent, 'First');
    assert.equal(saves.length, 2);
});

test('comments preserve the selection anchor, reply thread, and resolved state across responses', async t => {
    const root = comment('41', 1, 'Check this phrase', 1, 5);
    const reply = comment('42', 1, 'Checked', 1, 5, '41');
    const targetRuns = [run('x😀', 0), run(' word', 1)];
    const original = [plain.paragraphs[0], paragraph(1, targetRuns)];
    const annotated = [plain.paragraphs[0], paragraph(1, targetRuns, 'This paragraph contains comments.')];
    const fixture = await openWord(t, {
        data: { ...reviewable, paragraphs: original },
        reviewResponse: ({ kind }) => {
            switch (kind) {
                case 'comment': return { comments: [root], paragraphs: annotated };
                case 'reply': return { comments: [root, reply] };
                case 'resolve': return { comments: [{ ...root, resolved: true }, { ...reply, resolved: true }] };
                case 'reopen': return { comments: [root, reply] };
                case 'deleteComment': return { comments: [], paragraphs: original };
                default: assert.fail(`Unexpected review action ${kind}`);
            }
        },
    });
    const { editor, byId, document, saves, window } = fixture;
    const anchors = () => [...editor.querySelectorAll(`[data-comment-id="${root.id}"]`)];
    const first = textNode(fixture, editor.lastElementChild, 'x😀');
    const second = textNode(fixture, editor.lastElementChild, ' word');
    select(fixture, second, 3, first, 1);
    assert.equal(document.getSelection().toString(), '😀 wo');
    assert.equal(byId('add-comment').disabled, false);
    byId('add-comment').click();
    draftText(fixture, root.text);
    await submitReview(fixture);
    assertReviewSave(fixture, 1, { kind: 'comment', source: 1, start: 1, length: 5, text: root.text });
    assert.match(reviewItem(fixture, 'comment', '41').textContent, /Check this phrase/);
    assert.equal(anchors().map(anchor => anchor.textContent).join(''), '😀 wo');

    reviewAction(fixture, 'comment', '41', 'reply');
    draftText(fixture, reply.text);
    await submitReview(fixture);
    assertReviewSave(fixture, 2, { kind: 'reply', id: '41', source: 1, text: reply.text });
    assert.match(reviewItem(fixture, 'comment', '42').textContent, /Checked/);

    reviewAction(fixture, 'comment', '41', 'resolve');
    await setImmediate();
    assertReviewSave(fixture, 3, { kind: 'resolve', id: '41', source: 1 });
    assert.ok(anchors().length && anchors().every(anchor => anchor.classList.contains('resolved')));
    reviewAction(fixture, 'comment', '41', 'reopen');
    await setImmediate();
    assertReviewSave(fixture, 4, { kind: 'reopen', id: '41', source: 1 });
    let confirmed = false;
    window.confirm = () => confirmed;
    reviewAction(fixture, 'comment', '41', 'deleteComment');
    await setImmediate();
    assert.equal(saves.length, 4);
    confirmed = true;
    reviewAction(fixture, 'comment', '41', 'deleteComment');
    await setImmediate();
    assertReviewSave(fixture, 5, { kind: 'deleteComment', id: '41', source: 1 });
    assert.equal(byId('review-panel').querySelector('[data-comment-id]'), null);
    assert.deepEqual(anchors(), []);
    assert.equal(editor.lastElementChild.textContent, 'x😀 word');
    assert.equal(saves.length, 5);
});

test('read-only access can inspect review items without posting any changes', async t => {
    const inserted = revision('12', 0, 'insert', 'First', 0);
    const fixture = await openWord(t, {
        data: {
            ...reviewable, canEdit: false, canReview: false,
            paragraphs: [paragraph(0, [run('First', 0)], 'Contains tracked changes.'), plain.paragraphs[1]],
            revisions: [inserted],
            comments: [comment('41', 1, 'Review note', 0, 6)],
        },
    });
    const { byId, editor, saves } = fixture;
    const mode = byId('review-mode');
    assert.equal(mode.value, 'viewing');
    assert.equal(mode.querySelector('option[value="editing"]').disabled, true);
    assert.equal(mode.querySelector('option[value="suggesting"]').disabled, true);
    assert.equal(editor.getAttribute('contenteditable'), 'false');
    const items = [reviewItem(fixture, 'revision', inserted.id), reviewItem(fixture, 'comment', '41')];
    for (const button of items.flatMap(item => [...item.querySelectorAll('[data-review-action]')])) {
        assert.ok(button.disabled || button.closest('[hidden]'));
        button.click();
    }
    byId('add-comment').click();
    editor.firstElementChild.click();
    await setImmediate();
    assert.equal(byId('review-text').closest('form').hidden, true);
    assert.deepEqual(saves, []);
});

test('a review conflict preserves the draft and prevents resubmitting its stale version', async t => {
    const fixture = await openWord(t, { data: mergeable, conflict: true, fresh: remote });
    const { editor, byId, reads, saves } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    editor.firstElementChild.click();
    draftText(fixture, 'First with changes');
    await submitReview(fixture);
    assertReviewSave(fixture, 1, { kind: 'suggest', source: 0, text: 'First with changes' });
    assert.equal(byId('review-text').value, 'First with changes');
    assert.equal(byId('review-text').closest('form').hidden, false);
    assert.match(byId('notice-text').textContent, /The document has changed/i);
    byId('review-submit').click();
    await setImmediate();
    assert.equal(reads.length, 1);
    assert.equal(saves.length, 1);
});

test('an unreadable review response preserves the draft and blocks other writes', async t => {
    const fixture = await openWord(t, {
        data: reviewable,
        beforeSave: () => Response.json({ version: 'revision-2' }),
    });
    const { editor, byId, saves } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    editor.firstElementChild.click();
    draftText(fixture, 'First with changes');
    await submitReview(fixture);

    assert.equal(byId('review-text').value, 'First with changes');
    assert.equal(byId('review-submit').disabled, true);
    assert.match(byId('notice-text').textContent, /may have saved.*Copy your edits.*reopen.*review draft/i);
    byId('review-submit').click();
    byId('review-cancel').click();
    change(fixture, byId('review-mode'), 'editing');
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    hidePage(fixture);
    await saveShortcut(fixture);
    assert.equal(saves.length, 1);
    assert.match(editor.textContent, /First!/);
    assert.equal(byId('save').disabled, true);
});

test('review waits for pending ordinary changes and uses the returned version and CSRF token', async t => {
    const pending = Promise.withResolvers();
    const inserted = revision('12', 0, 'insert', 'First', 0);
    t.after(pending.resolve);
    const fixture = await openWord(t, {
        data: {
            ...reviewable,
            paragraphs: [paragraph(0, [run('First', 0)], 'Contains tracked changes.'), plain.paragraphs[1]],
            revisions: [inserted],
        },
        beforeSave: () => pending.promise,
        reviewResponse: (_action, { paragraphs }) => ({
            paragraphs: [plain.paragraphs[0], paragraphs[1]], revisions: [],
        }),
    });
    const { byId, editor, saves } = fixture;
    assert.equal(byId('review-mode').value, 'editing');
    await typeText(fixture, textNode(fixture, editor.lastElementChild, 'Second'), 6, '!');
    reviewAction(fixture, 'revision', inserted.id, 'accept');
    await setImmediate();
    assert.equal(saves.length, 1);
    assert.equal(saves[0].body.paragraphs[1].runs[0].text, 'Second!');
    pending.resolve();
    await setImmediate();
    assertReviewSave(fixture, 2, { kind: 'accept', id: inserted.id, source: 0 });
    assert.equal(saves.length, 2);
    assert.equal(editor.lastElementChild.textContent, 'Second!');
    assert.equal(editor.querySelector('[data-revision-id]'), null);
});

test('the toolbar shows Normal defaults without adding direct formatting', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, byId, document, saves, status } = fixture;
    const font = byId('font-family');
    const size = byId('font-size');
    assert.equal(document.querySelector('.library-link').getAttribute('href'), '/custom/library');
    const tools = [...byId('tools').querySelectorAll('button, select')];
    assert.equal(tools[tools.indexOf(font) + 1], size);
    assert.equal(tools[tools.indexOf(size) + 1].dataset.mark, 'bold');
    assert.equal(byId('style-name').textContent, 'Normal');
    assert.equal(font.selectedOptions[0].textContent, 'Aptos (style)');
    assert.equal(size.selectedOptions[0].textContent, '12 pt (style)');
    assert.equal(status(), 'saved');

    const node = textNode(fixture, editor.firstElementChild, 'First');
    select(fixture, node, 0, node, 5);
    change(fixture, font, 'Aptos');
    change(fixture, size, '12');
    assert.equal(font.dataset.source, 'explicit');
    assert.equal(size.dataset.source, 'explicit');
    assert.equal(font.options[0].textContent, 'Use style font');
    assert.equal(size.options[0].textContent, 'Use style size');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[0].runs, [run('First', 0, { font: 'Aptos', size: 12 })]);
    change(fixture, font, '');
    change(fixture, size, '');
    assert.equal(font.dataset.source, 'inherited');
    assert.equal(size.dataset.source, 'inherited');
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs, plain.paragraphs);
});

test('style keyboard navigation previews without changing text and commits to the selected paragraph', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, document, byId, status, saves } = fixture;
    const trigger = byId('paragraph-style');
    const options = byId('style-options');
    const node = textNode(fixture, editor.lastElementChild, 'Second');
    select(fixture, node, 1, node, 5);
    press(fixture, editor, 'F10', { altKey: true });
    assert.equal(document.activeElement, trigger);
    press(fixture, trigger, ' ');
    assert.equal(trigger.getAttribute('aria-expanded'), 'true');
    assert.deepEqual([...options.children].map(option => option.textContent), ['Normal', 'Heading 1', 'Heading 2', 'Heading 3', 'Quote']);
    press(fixture, trigger, 'End');
    assert.equal(trigger.getAttribute('aria-activedescendant'), 'style-quote');
    press(fixture, trigger, 'Escape');
    assert.equal(options.hidden, true);
    assert.equal(document.activeElement, trigger);
    assert.equal(status(), 'saved');
    press(fixture, trigger, 'ArrowDown');
    press(fixture, trigger, 'Home');
    press(fixture, trigger, 'ArrowDown');
    assert.equal(trigger.getAttribute('aria-activedescendant'), 'style-heading1');
    assert.equal(options.querySelector('[aria-selected=true]').id, 'style-normal');
    press(fixture, trigger, 'Enter');
    assert.equal(options.hidden, true);
    assert.equal(trigger.hasAttribute('aria-activedescendant'), false);
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'econ');
    assert.equal(editor.lastElementChild.tagName, 'H1');
    assert.equal(options.querySelector('[aria-selected=true]').id, 'style-heading1');
    assert.equal(byId('font-size').selectedOptions[0].textContent, '21 pt (style)');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [plain.paragraphs[0], { ...plain.paragraphs[1], style: 'heading1' }]);
});

test('pointer activation preserves the selection, respects mixed styles and closes on outside interaction', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, window, document, byId } = fixture;
    const trigger = byId('paragraph-style');
    const options = byId('style-options');
    trigger.click();
    document.body.dispatchEvent(new window.PointerEvent('pointerdown', { bubbles: true, pointerType: 'touch' }));
    assert.equal(options.hidden, true);
    trigger.click();
    byId('font-family').focus();
    assert.equal(options.hidden, true);
    for (const [style, size] of [['heading2', 17], ['heading3', 14]]) {
        trigger.click();
        byId('style-' + style).firstElementChild.click();
        assert.equal(byId('font-size').selectedOptions[0].textContent, `${size} pt (style)`);
    }
    select(fixture, textNode(fixture, editor.firstElementChild, 'First'), 2,
        textNode(fixture, editor.lastElementChild, 'Second'), 3);
    assert.equal(byId('style-name').textContent, 'Mixed styles');
    assert.equal(byId('font-size').dataset.source, 'mixed');
    assert.equal(byId('font-family').dataset.source, 'inherited');
    change(fixture, byId('font-size'), '');
    assert.equal(byId('font-size').selectedOptions[0].textContent, 'Mixed');
    trigger.click();
    assert.equal(options.querySelector('[aria-selected=true]'), null);
    byId('style-quote').click();
    assert.equal(editor.querySelectorAll('blockquote').length, 2);
    assert.equal(byId('font-size').selectedOptions[0].textContent, '12 pt (style)');
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSec');
});

test('style samples use the same typography as the document', async t => {
    const { editor, byId, document, window } = await openWord(t, { data: plain });
    const sheet = document.createElement('style');
    sheet.textContent = await readFile(new URL('word.css', assets), 'utf8');
    document.head.append(sheet);
    for (const style of ['normal', 'heading1', 'heading2', 'heading3', 'quote']) {
        byId('paragraph-style').click();
        const sample = byId('style-' + style).firstElementChild;
        const preview = window.getComputedStyle(sample);
        sample.click();
        const applied = window.getComputedStyle(editor.firstElementChild);
        for (const property of ['fontFamily', 'fontSize', 'fontStyle', 'fontWeight', 'color', 'borderLeftWidth']) {
            assert.equal(preview[property], applied[property], `${style} ${property}`);
        }
    }
});

test('the font controls distinguish custom values, inherited values and mixed selections', async t => {
    const fixture = await openWord(t, { data: {
        ...plain,
        paragraphs: [paragraph(0, [run('A', 0, { font: 'Cambria', size: 11.5 }), run('B', 1)])],
    } });
    const { editor, byId } = fixture;
    const font = byId('font-family');
    const size = byId('font-size');
    assert.equal(font.value, 'Cambria');
    assert.equal(size.value, '11.5');
    select(fixture, textNode(fixture, editor, 'A'), 0, textNode(fixture, editor, 'B'), 1);
    for (const control of [font, size]) {
        assert.equal(control.dataset.source, 'mixed');
        assert.equal(control.selectedOptions[0].textContent, 'Mixed');
        change(fixture, control, '');
        assert.equal(control.dataset.source, 'inherited');
    }
});

test('idle autosave pauses during composition and reports Autosaved', { timeout: 5000 }, async t => {
    const started = Promise.withResolvers();
    const fixture = await openWord(t, { data: plain, beforeSave: started.resolve });
    const { editor, window, byId, saves, status } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    editor.dispatchEvent(new window.CompositionEvent('compositionstart', { bubbles: true }));
    hidePage(fixture);
    await setImmediate();
    assert.equal(saves.length, 0);
    editor.dispatchEvent(new window.CompositionEvent('compositionend', { bubbles: true }));
    await started.promise;
    await setImmediate();
    assert.equal(saves.length, 1);
    assert.equal(saves[0].body.paragraphs[0].runs[0].text, 'First!');
    assert.equal(status(), 'saved');
    assert.equal(byId('save-status').textContent, 'Autosaved');
});

test('Back waits for an autosave and saves newer edits before returning to the opener', async t => {
    const referrer = 'https://cellbridge.test/custom/folder?sort=recent';
    const pending = Promise.withResolvers();
    const fixture = await openWord(t, { data: plain, referrer, beforeSave: () => pending.promise });
    const { editor, document, window, byId, saves, status } = fixture;
    const back = document.querySelector('.library-link');
    assert.equal(back.href, referrer);
    const visited = [];
    window.navigation = {
        currentEntry: { index: 1 },
        entries: () => [{ url: referrer, index: 0, key: 'folder' }],
        traverseTo(key) {
            visited.push(key);
            return { committed: Promise.resolve() };
        },
    };
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    hidePage(fixture);
    await setImmediate();
    assert.equal(status(), 'saving');
    await typeText(fixture, textNode(fixture, editor, 'Second'), 6, '?');
    back.click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assert.deepEqual(visited, []);
    pending.resolve();
    await setImmediate();
    assert.equal(saves.length, 2);
    assert.equal(saves[1].body.paragraphs[1].runs[0].text, 'Second?');
    assert.equal(saves[1].body.version, 'revision-2');
    assert.equal(saves[1].token, 'token-2');
    assert.equal(byId('save-status').textContent, 'Saved');
    assert.deepEqual(visited, ['folder']);
});

test('ordinary imported text is editable and retains its font, size, color and source run', async t => {
    const fixture = await openWord(t);
    const { editor, byId, saves, status } = fixture;
    const [ordinary, protectedBlock, next] = editor.children;
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assert.equal(ordinary.hasAttribute('data-protected'), false);
    assert.equal(next.hasAttribute('data-protected'), false);
    assert.equal(protectedBlock.getAttribute('contenteditable'), 'false');
    assert.equal(protectedBlock.textContent, 'Preserved table cell');
    assert.equal(byId('protected-note').hidden, false);

    const text = textNode(fixture, ordinary, 'Alpha');
    assert.equal(text.parentElement.closest('[style*="font-family"]').style.fontFamily.replaceAll('"', ''), 'Calibri');
    assert.equal(text.parentElement.closest('[style*="font-size"]').style.fontSize, '14pt');
    assert.equal(text.parentElement.closest('[style*="color"]').style.color, 'rgb(49, 91, 135)');

    await typeText(fixture, text, 2, '!');
    assert.equal(ordinary.textContent, 'Al!pha Omega');
    assert.equal(status(), 'dirty');
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.equal(saves.length, 1);
    assert.deepEqual(saves[0], {
        token: imported.csrfToken,
        body: {
            version: imported.version,
            paragraphs: [
                paragraph(0, [run('Al!pha', 0, typography), run(' Omega', 1)]),
                ...imported.paragraphs.slice(1),
            ],
        },
    });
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
    const { editor, byId, reads, saves, status } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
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
