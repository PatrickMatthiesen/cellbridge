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

async function openWord(t, {
    conflict = false, data = imported, beforeSave, reviewResponse, objectResponse, referrer, fresh, peerCanWrite,
} = {}) {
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
    // jsdom does not implement a dialog's top layer or default Escape action.
    window.HTMLDialogElement.prototype.showModal ??= function () { this.open = true; };
    window.HTMLDialogElement.prototype.close ??= function () { this.open = false; };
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
        const response = await beforeSave?.(saves.length, options);
        if (response) return response;
        if (conflict) return conflictResponse();
        const revision = saves.length + 1;
        let update;
        if (body.review) {
            assert.ok(reviewResponse, 'Unexpected review request');
            update = await reviewResponse(body.review, current);
        } else if (body.objectEdit) {
            assert.ok(objectResponse, 'Unexpected object request');
            update = await objectResponse(body.objectEdit, current);
        } else {
            update = {
                paragraphs: body.paragraphs.map((block, source) => {
                    if (block.readOnly) return { ...block, source };
                    const before = current.paragraphs.find(paragraph => paragraph.source === block.source);
                    const { lineSpacing, lineRule, lineTwips, ...paragraph } = block;
                    const { lineSpacing: previousMultiple, lineRule: previousRule, lineTwips: previousTwips } = before ?? {};
                    const spacing = lineSpacing != null ? { lineSpacing }
                        : lineRule === 'inherit' ? {}
                        : lineRule != null ? { lineRule, lineTwips }
                        : { lineSpacing: previousMultiple, lineRule: previousRule, lineTwips: previousTwips };
                    return {
                        ...paragraph, ...spacing, source, runs: block.runs.map((entry, sourceRun) => {
                            const original = before?.runs.find(run => run.sourceRun === entry.sourceRun);
                            const run = { ...entry, sourceRun };
                            if (entry.highlight === 'inherit') delete run.highlight;
                            else if (entry.highlight == null && original?.highlight != null) run.highlight = original.highlight;
                            return run;
                        }),
                    };
                }),
            };
            if (current.layout) update.layout = {
                ...current.layout,
                blocks: body.paragraphs.map(block => current.layout.blocks[block.source] ?? {}),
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
        const range = document.getSelection().getRangeAt(0);
        if (node.nodeType === window.Node.TEXT_NODE) {
            node.insertData(offset, text);
            range.setStart(node, offset + text.length);
        } else {
            const inserted = document.createTextNode(text);
            range.insertNode(inserted);
            range.setStart(inserted, text.length);
        }
        range.collapse(true);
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

test('a peer refresh preserves a table selection after a repeated header', async t => {
    const table = {
        columns: [1000],
        rows: ['Header', 'Selected text'].map((text, index) => ({
            header: index === 0,
            cells: [{ paragraphs: [{ offset: index ? 7 : 0, runs: [run(text, null)] }] }],
        })),
    };
    const data = {
        ...imported, presenceScope: collaborative.presenceScope,
        paragraphs: [imported.paragraphs[0], paragraph(1, [run('Header\nSelected text', null)], 'Table')],
        layout: { blocks: [{}, { table }] },
    };
    const fresh = {
        ...data,
        version: peerRevision.version,
        paragraphs: [...peerRevision.paragraphs.slice(0, 2), { ...data.paragraphs[1], source: 2 }],
        layout: { blocks: [{}, {}, { table }] },
    };
    const fixture = await openWord(t, { data, fresh });
    const { editor, document } = fixture;
    const preview = editor.children[1];
    const repeat = preview.querySelector('thead tr').cloneNode(true);
    repeat.className = 'word-repeated-header';
    repeat.setAttribute('inert', '');
    preview.querySelector('tbody').prepend(repeat);
    preview.focus();
    const text = textNode(fixture, preview, 'Selected text');
    const selection = document.getSelection();
    selection.setBaseAndExtent(text, 8, text, 2);

    await fixture.advance(5000, fresh.version);

    const refreshed = editor.children[2];
    assert.equal(document.activeElement, refreshed);
    assert.equal(selection.toString(), 'lected');
    assert.equal(selection.anchorNode, textNode(fixture, refreshed, 'Selected text'));
    assert.equal(selection.anchorOffset, 8);
    assert.equal(selection.focusOffset, 2);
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
            const { editor, byId, reads, saves, status, document } = fixture;
            if (kind === 'review') change(fixture, byId('review-mode'), 'suggesting');
            await fixture.advance(5000, peerRevision.version);
            assert.equal(reads.length, 2);
            if (kind === 'typing') {
                await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
            } else {
                await typeText(fixture, textNode(fixture, editor, 'First'), 5, ' suggestion');
            }
            reading.resolve(peerRevision);
            await setImmediate();

            assert.equal(saves.length, 0);
            assert.equal(status(), 'dirty');
            if (kind === 'typing') {
                assert.equal(editor.textContent, 'First!Second');
            } else {
                assert.equal(byId('review-mode').value, 'suggesting');
                assert.equal(document.activeElement, editor);
                assert.equal(editor.firstElementChild.textContent, 'First suggestion');
                assert.equal(editor.querySelector('.suggest-insert').textContent, ' suggestion');

                byId('suggest-cancel').click();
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

test('tracked change navigation follows document order, skips comments, and works in Viewing', async t => {
    const first = revision('1', 0, 'insert', 'First', 0);
    const second = revision('1', 1, 'insert', 'Second', 0);
    const fixture = await openWord(t, {
        data: {
            ...reviewable,
            paragraphs: plain.paragraphs.map(block => paragraph(block.source, block.runs, 'Reviewed.')),
            revisions: [second, first],
            comments: [comment('3', 0, 'Check this', 4, 1)],
        },
    });
    const { byId, document, editor, saves, window } = fixture;
    const previous = byId('review-previous');
    const next = byId('review-next');
    const position = byId('review-position');
    const current = () => byId('review-items').querySelector('[aria-current="true"]');
    const locations = [];
    window.HTMLElement.prototype.scrollIntoView = function ({ block }) {
        if (editor.contains(this)) locations.push([this, block]);
    };

    change(fixture, byId('review-mode'), 'suggesting');
    assert.equal(position.textContent, '0 of 2');
    next.focus();
    next.click();
    assert.equal(current().dataset.source, '0');
    assert.equal(position.textContent, '1 of 2');
    assert.equal(previous.getAttribute('aria-disabled'), 'true');
    previous.click();
    assert.equal(current().dataset.source, '0');
    next.click();
    assert.equal(document.activeElement, next);
    assert.equal(current().dataset.source, '1');
    assert.equal(position.textContent, '2 of 2');
    assert.equal(next.getAttribute('aria-disabled'), 'true');
    next.click();
    assert.deepEqual(locations, [...editor.children].map(block => [block.querySelector('[data-revision-id]'), 'center']));

    editor.firstElementChild.querySelector('[data-revision-id]').click();
    assert.equal(document.activeElement, current());
    assert.equal(position.textContent, '1 of 2');
    const note = reviewItem(fixture, 'comment', '3');
    note.querySelector('.review-jump').click();
    assert.equal(current(), note);
    assert.equal(position.textContent, '0 of 2');
    reviewAction(fixture, 'comment', '3', 'reply');
    draftText(fixture, 'Draft reply');
    assert.equal(previous.getAttribute('aria-disabled'), 'true');
    assert.equal(next.getAttribute('aria-disabled'), 'true');
    next.click();
    assert.equal(current(), note);
    assert.equal(byId('review-text').value, 'Draft reply');
    byId('review-cancel').click();

    change(fixture, byId('review-mode'), 'viewing');
    byId('review-toggle').click();
    previous.click();
    assert.equal(current().dataset.source, '1');
    assert.equal(position.textContent, '2 of 2');
    assert.deepEqual(locations.at(-1), [editor.lastElementChild, 'center']);
    assert.equal(current().querySelector('[data-review-action]'), null);
    assert.deepEqual(saves, []);
});

test('a saved decision advances across a paragraph join and falls back at the last change', async t => {
    const reviewed = (source, text) => paragraph(source, [run(text, 0)], 'Reviewed.');
    const earlier = revision('10', 0, 'delete', 'old', 4, 0);
    const paragraphBreak = revision('11', 0, 'paragraphDelete', '¶', 4, 0);
    const successor = revision('12', 1, 'insert', 'second', 0);
    const last = revision('13', 2, 'insert', 'last', 0);
    const joined = { ...successor, id: 'insert:22', source: 0, start: 4 };
    const shifted = { ...last, id: 'insert:23', source: 1 };
    const note = comment('3', 2, 'Keep the comment', 0, 0);
    const fixture = await openWord(t, {
        data: {
            ...reviewable,
            paragraphs: [reviewed(0, 'keep'), reviewed(1, 'second'), reviewed(2, 'last')],
            revisions: [earlier, paragraphBreak, successor, last],
            comments: [note],
        },
        reviewResponse: ({ id }) => {
            if (id === paragraphBreak.id) return {
                paragraphs: [reviewed(0, 'keepsecond'), reviewed(1, 'last')],
                revisions: [earlier, joined, shifted], comments: [{ ...note, source: 1 }],
            };
            if (id === shifted.id) return {
                paragraphs: [reviewed(0, 'keepsecond'), reviewed(1, '')], revisions: [earlier, joined],
            };
            if (id === joined.id) return {
                paragraphs: [reviewed(0, 'keep'), reviewed(1, '')], revisions: [earlier],
            };
            assert.equal(id, earlier.id);
            return { paragraphs: [paragraph(0, [run('keep', 0)]), reviewed(1, '')], revisions: [] };
        },
    });
    const { byId, document, editor, saves, window } = fixture;
    const position = byId('review-position');
    const locations = [];
    window.HTMLElement.prototype.scrollIntoView = function () {
        if (editor.contains(this)) locations.push(this.dataset.revisionId);
    };
    async function decide(id, action, nextId, count) {
        reviewAction(fixture, 'revision', id, action);
        await setImmediate();
        assert.equal(position.textContent, count);
        const current = byId('review-items').querySelector('[aria-current="true"]');
        if (nextId) {
            assert.equal(current?.dataset.revisionId, nextId);
            assert.equal(document.activeElement, current);
            assert.equal(locations.at(-1), nextId);
        } else {
            assert.equal(current, null);
            assert.equal(document.activeElement, byId('review-heading'));
        }
    }

    await decide(paragraphBreak.id, 'accept', joined.id, '2 of 3');
    await decide(shifted.id, 'reject', joined.id, '2 of 2');
    await decide(joined.id, 'reject', earlier.id, '1 of 1');
    await decide(earlier.id, 'accept', null, '0 of 0');
    assert.equal(byId('review-previous').getAttribute('aria-disabled'), 'true');
    assert.equal(byId('review-next').getAttribute('aria-disabled'), 'true');
    assert.ok(reviewItem(fixture, 'comment', note.id));
    assert.equal(saves.length, 4);
    assertReviewSave(fixture, 1, { kind: 'accept', id: paragraphBreak.id, source: 0 });
    assertReviewSave(fixture, 2, { kind: 'reject', id: shifted.id, source: 1 });
    assertReviewSave(fixture, 3, { kind: 'reject', id: joined.id, source: 0 });
});

test('a failed decision preserves the active change and restores focus to its action', async t => {
    const first = revision('1', 0, 'insert', 'First', 0);
    const second = revision('2', 1, 'insert', 'Second', 0);
    const fixture = await openWord(t, {
        data: {
            ...reviewable,
            paragraphs: plain.paragraphs.map(block => paragraph(block.source, block.runs, 'Reviewed.')),
            revisions: [first, second],
        },
        beforeSave: () => Response.json({ error: 'Document locked.' }, { status: 423 }),
    });
    const { byId, document, editor, saves } = fixture;
    byId('review-next').click();
    const card = reviewItem(fixture, 'revision', first.id);
    const action = card.querySelector('[data-review-action="accept"]');
    action.focus();
    action.click();
    assert.equal(action.disabled, true);
    assert.equal(document.activeElement, card);
    assert.equal(byId('review-next').getAttribute('aria-disabled'), 'true');
    await setImmediate();
    assert.equal(byId('review-position').textContent, '1 of 2');
    assert.equal(card.getAttribute('aria-current'), 'true');
    assert.equal(byId('review-next').getAttribute('aria-disabled'), 'false');
    assert.equal(document.activeElement, action);
    assert.ok(editor.querySelector(`[data-revision-id="${first.id}"]`));
    assert.match(byId('notice-text').textContent, /locked/);
    assert.equal(saves.length, 1);
});

test('review responses leave focus where the user moved it during the request', async t => {
    const first = revision('1', 0, 'insert', 'First', 0);
    const second = revision('2', 1, 'insert', 'Second', 0);
    const paragraphs = plain.paragraphs.map(block => paragraph(block.source, block.runs, 'Reviewed.'));
    let respond;
    const fixture = await openWord(t, {
        data: { ...reviewable, paragraphs, revisions: [first, second] },
        beforeSave: () => new Promise(resolve => { respond = resolve; }),
        reviewResponse: () => ({ paragraphs, revisions: [second] }),
    });
    const { byId, document } = fixture;
    const toggle = byId('review-toggle');
    byId('review-next').click();
    for (const response of [Response.json({ error: 'Document locked.' }, { status: 423 }), undefined]) {
        reviewAction(fixture, 'revision', first.id, 'accept');
        await setImmediate();
        toggle.focus();
        respond(response);
        await setImmediate();
        assert.equal(document.activeElement, toggle);
    }
    assert.equal(reviewItem(fixture, 'revision', second.id).getAttribute('aria-current'), 'true');
});

test('review navigation rechecks the marker after pagination and stops after wheel input', async t => {
    const first = revision('1', 0, 'insert', 'First', 0);
    const second = revision('2', 1, 'insert', 'Second', 0);
    const fixture = await openWord(t, {
        data: {
            ...reviewable,
            paragraphs: plain.paragraphs.map(block => paragraph(block.source, block.runs, 'Reviewed.')),
            revisions: [first, second],
        },
    });
    const { byId, document, editor, window } = fixture;
    const frames = [];
    const scrolls = [];
    let markerTop = 200;
    Object.defineProperty(document.documentElement, 'clientHeight', { value: 800 });
    byId('editor-chrome').getBoundingClientRect = () => new window.DOMRect(0, 0, 375, 140);
    const panel = byId('review-panel');
    panel.style.position = 'fixed';
    panel.getBoundingClientRect = () => new window.DOMRect(0, 440, 375, 360);
    for (const marker of editor.querySelectorAll('[data-revision-id]')) {
        marker.getBoundingClientRect = () => new window.DOMRect(20, markerTop, 60, 20);
    }
    window.requestAnimationFrame = callback => frames.push(callback);
    window.scrollBy = (_, top) => { scrolls.push(top); markerTop -= top; };

    const next = byId('review-next');
    next.focus();
    next.click();
    assert.deepEqual(scrolls, []);
    frames.shift()();
    markerTop = 600;
    frames.shift()();
    assert.ok(markerTop >= 148 && markerTop + 20 <= 432);
    assert.equal(document.activeElement, next);
    assert.equal(frames.length, 0);

    next.click();
    markerTop = 600;
    document.dispatchEvent(new window.WheelEvent('wheel'));
    frames.shift()();
    assert.equal(scrolls.length, 1);
    assert.equal(frames.length, 0);
});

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
    const { byId, editor, saves } = fixture;
    const mode = byId('review-mode');
    assert.equal(mode.value, 'suggesting');
    assert.equal(mode.querySelector('option[value="editing"]').disabled, true);
    assert.equal(editor.getAttribute('contenteditable'), 'true');

    await typeText(fixture, textNode(fixture, editor, 'First'), 2, ' draft ');
    assert.equal(editor.firstElementChild.textContent, 'Fi draft rst');
    assert.equal(editor.querySelector('.suggest-insert').textContent, ' draft ');
    assert.equal(byId('review-form').hidden, true);
    assert.equal(byId('review-panel').hidden, true);
    assert.equal(byId('save').disabled, true);
    hidePage(fixture);
    await saveShortcut(fixture);
    assert.deepEqual(saves, []);
    press(fixture, editor, 'Escape');
    assert.equal(editor.querySelector('#suggest-actions'), null);
    assert.equal(editor.firstElementChild.textContent, 'First');

    await typeText(fixture, textNode(fixture, editor, 'First'), 5, ' revised');
    press(fixture, editor, 'Enter', { ctrlKey: true });
    await setImmediate();
    assert.equal(saves.length, 1);
    assertReviewSave(fixture, 1, { kind: 'suggest', source: 0, text: 'First revised' });
    assert.equal(editor.firstElementChild.textContent, 'First revised');
    assert.equal(editor.querySelector('.revision-insert').textContent, ' revised');
    assert.equal(editor.querySelector('#suggest-actions'), null);
});

function pasteSuggestion({ editor, window }, text) {
    const event = new window.Event('paste', { bubbles: true, cancelable: true });
    event.clipboardData = { getData: type => type === 'text/plain' ? text : '' };
    editor.dispatchEvent(event);
    assert.equal(event.defaultPrevented, true);
}

test('inline suggestion replacements protect other paragraphs and keep draft undo local', async t => {
    const data = { ...imported, canReview: true, revisions: [], comments: [] };
    const fixture = await openWord(t, { data });
    const { editor, byId, saves } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    const first = textNode(fixture, editor, 'Alpha');
    const next = textNode(fixture, editor, 'Next paragraph');
    select(fixture, first, 0, next, 4);
    pasteSuggestion(fixture, 'Crossing a protected block');
    assert.equal(editor.querySelector('#suggest-actions'), null);

    select(fixture, first, 0, first, 5);
    pasteSuggestion(fixture, 'Beta!');
    assert.equal(editor.querySelector('.suggest-delete').textContent, 'Alpha');
    assert.equal(editor.querySelector('.suggest-insert').textContent, 'Beta!');
    assert.equal(editor.children[2].textContent, 'Preserved table cell');
    select(fixture, next, 4);
    pasteSuggestion(fixture, ' draft elsewhere');
    assert.equal(editor.lastElementChild.textContent, 'Next paragraph');

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(editor.firstElementChild.textContent, 'Alpha Omega');
    assert.equal(byId('suggest-submit').disabled, true);
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    assert.equal(editor.querySelector('.suggest-insert').textContent, 'Beta!');
    byId('suggest-cancel').click();
    assert.equal(editor.firstElementChild.textContent, 'Alpha Omega');
    assert.equal(editor.querySelector('#suggest-actions'), null);
    assert.deepEqual(saves, []);
});

test('a backward selection across editable paragraphs supports typing, undo, redo and one review save', async t => {
    const fixture = await openWord(t, {
        data: reviewable,
        reviewResponse: () => ({
            paragraphs: [paragraph(0, [run('FiX', 0)], 'Contains tracked changes.'),
                paragraph(1, [run('ond', 0)], 'Contains tracked changes.')],
            revisions: [revision('27', 0, 'insert', 'X', 2)],
        }),
    });
    const { editor, byId, window, saves } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    select(fixture, textNode(fixture, editor, 'Second'), 3, textNode(fixture, editor, 'First'), 2);
    await setImmediate();
    const typing = new window.InputEvent('beforeinput', {
        inputType: 'insertText', data: 'X', bubbles: true, cancelable: true,
    });
    editor.dispatchEvent(typing);
    assert.equal(typing.defaultPrevented, true);
    assert.equal(editor.querySelector('.suggest-delete').textContent, 'rst¶Sec');
    assert.equal(editor.querySelector('.suggest-insert').textContent, 'X');
    assert.equal(saves.length, 0);

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(byId('suggest-submit').disabled, true);
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    assert.equal(byId('suggest-submit').disabled, false);
    byId('suggest-submit').click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assertReviewSave(fixture, 1, {
        kind: 'suggest', source: 0, start: 2, endSource: 1, end: 3, replacementParagraphs: ['X'],
    });
    assert.equal(editor.querySelector('.revision-insert').textContent, 'X');
});

test('multiline paste and deleting a paragraph break are draft-only until submitted', async t => {
    const fixture = await openWord(t, {
        data: reviewable,
        reviewResponse: () => ({
            paragraphs: plain.paragraphs,
            revisions: [revision('27', 0, 'paragraphDelete', '¶', 5)],
        }),
    });
    const { editor, byId, saves } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    select(fixture, textNode(fixture, editor, 'First'), 2, textNode(fixture, editor, 'Second'), 3);
    await setImmediate();
    pasteSuggestion(fixture, 'a\r\n\r\nb');
    assert.deepEqual([...editor.querySelectorAll('.suggest-insert')].map(mark => mark.textContent), ['a', '¶', '¶', 'b']);
    press(fixture, editor, 'Escape');
    assert.equal(editor.querySelector('.suggest-delete'), null);
    assert.deepEqual(saves, []);

    select(fixture, textNode(fixture, editor, 'Second'), 0);
    await setImmediate();
    press(fixture, editor, 'Backspace');
    assert.equal(editor.querySelector('.suggest-delete').textContent, '¶');
    byId('suggest-submit').click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assertReviewSave(fixture, 1, {
        kind: 'suggest', source: 0, start: 5, endSource: 1, end: 0, replacementParagraphs: [''],
    });
});

test('Enter and multiline paste submit paragraph splits while Shift+Enter stays a soft break', async t => {
    const fixture = await openWord(t, {
        data: reviewable,
        reviewResponse: () => ({ paragraphs: plain.paragraphs, revisions: [] }),
    });
    const { editor, byId, saves } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    select(fixture, textNode(fixture, editor, 'First'), 2);
    await setImmediate();
    press(fixture, editor, 'Enter');
    pasteSuggestion(fixture, 'a\nb');
    press(fixture, editor, 'Enter', { shiftKey: true });
    byId('suggest-submit').click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assertReviewSave(fixture, 1, {
        kind: 'suggest', source: 0, start: 2, endSource: 0, end: 2, replacementParagraphs: ['', 'a', 'b\n'],
    });
});

test('a locked suggestion remains editable and can be retried', async t => {
    const data = { ...reviewable, paragraphs: [paragraph(0, [run('Seen 😀 today', 0)])] };
    const fixture = await openWord(t, {
        data,
        beforeSave: number => number === 1 ? Response.json({ error: 'The file is locked.' }, { status: 423 }) : undefined,
        reviewResponse: ({ text }) => ({
            paragraphs: [paragraph(0, [run(text, 0)], 'Contains tracked changes.')],
            revisions: [revision('27', 0, 'insert', '😁', 5)],
        }),
    });
    const { editor, byId } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    const text = textNode(fixture, editor, 'Seen 😀 today');
    select(fixture, text, 5, text, 7);
    pasteSuggestion(fixture, '😁');
    assert.equal(editor.querySelector('.suggest-delete').textContent, '😀');
    assert.equal(editor.querySelector('.suggest-insert').textContent, '😁');
    byId('suggest-submit').click();
    await setImmediate();
    assert.match(byId('notice-text').textContent, /locked/i);
    assert.equal(byId('suggest-submit').disabled, false);
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assertReviewSave(fixture, 1, { kind: 'suggest', source: 0, text: 'Seen 😁 today' });

    await typeText(fixture, textNode(fixture, editor, ' today'), 6, '!');
    byId('suggest-submit').click();
    await setImmediate();
    assert.deepEqual(fixture.saves[1], {
        token: 'token-1',
        body: { version: 'revision-1', review: { kind: 'suggest', source: 0, text: 'Seen 😁 today!' } },
    });
    assert.equal(editor.firstElementChild.textContent, 'Seen 😁 today!');
    assert.equal(editor.querySelector('#suggest-actions'), null);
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
    assert.equal(reviewItem(fixture, 'revision', deleted.id).getAttribute('aria-current'), 'true');
    assert.equal(byId('review-position').textContent, '1 of 1');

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
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, ' with changes');
    byId('suggest-submit').click();
    await setImmediate();
    assertReviewSave(fixture, 1, { kind: 'suggest', source: 0, text: 'First with changes' });
    assert.equal(editor.firstElementChild.textContent, 'First with changes');
    assert.equal(byId('suggest-submit').disabled, true);
    assert.equal(byId('copy-text').textContent, 'Copy suggested paragraph');
    assert.match(byId('notice-text').textContent, /The document has changed/i);
    byId('suggest-submit').click();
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
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, ' with changes');
    byId('suggest-submit').click();
    await setImmediate();

    assert.equal(editor.firstElementChild.textContent, 'First with changes');
    assert.equal(byId('suggest-submit').disabled, true);
    assert.match(byId('notice-text').textContent, /may have saved.*Copy your edits.*reopen.*suggested paragraph/i);
    byId('suggest-submit').click();
    byId('suggest-cancel').click();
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

test('the highlight palette supports keyboard navigation without changing the backward selection', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, document, byId, saves, status } = fixture;
    const trigger = byId('text-highlight');
    const options = byId('highlight-options');
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 4, first, 1);
    trigger.focus();
    press(fixture, trigger, ' ');
    assert.equal(trigger.getAttribute('aria-expanded'), 'true');
    assert.deepEqual([...options.children].map(option => option.getAttribute('aria-label') ?? option.textContent), [
        'Yellow', 'Green', 'Cyan', 'Magenta', 'Red', 'Blue', 'Dark yellow', 'Light gray', 'No color',
    ]);
    press(fixture, trigger, 'Home');
    press(fixture, trigger, 'ArrowDown');
    press(fixture, trigger, 'ArrowRight');
    assert.equal(trigger.getAttribute('aria-activedescendant'), 'highlight-blue');
    press(fixture, trigger, 'Escape');
    assert.equal(options.hidden, true);
    assert.equal(document.activeElement, trigger);
    assert.equal(status(), 'saved');
    press(fixture, trigger, 'Enter');
    press(fixture, trigger, 'Home');
    press(fixture, trigger, 'ArrowRight');
    press(fixture, trigger, 'Enter');
    assert.equal(document.activeElement, editor);
    const selection = document.getSelection();
    assert.equal(selection.toString(), 'irs');
    const prefix = document.createRange();
    prefix.setStart(editor.firstElementChild, 0);
    prefix.setEnd(selection.anchorNode, selection.anchorOffset);
    assert.equal(prefix.toString(), 'Firs');
    prefix.setEnd(selection.focusNode, selection.focusOffset);
    assert.equal(prefix.toString(), 'F');
    assert.equal(trigger.style.getPropertyValue('--highlight-color'), '#00ff00');
    assert.equal(options.querySelector('[aria-selected="true"]').id, 'highlight-green');
    assert.equal(editor.querySelector('[style*="background-color"]').style.backgroundColor, 'rgb(0, 255, 0)');
    assert.equal(status(), 'dirty');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        paragraph(0, [run('F', 0), run('irs', 0, { highlight: 'green' }), run('t', 0)]), plain.paragraphs[1],
    ]);
});

test('clear formatting clears mixed highlights and keeps imported line spacing and protected metadata', async t => {
    const table = {
        ...paragraph(1, [run('Protected', 0, { highlight: 'darkMagenta' })], 'Protected content'),
        lineRule: 'atLeast',
        lineTwips: 485,
        serverMetadata: { table: true },
    };
    const fixture = await openWord(t, { data: {
        ...plain,
        paragraphs: [{ ...paragraph(0, [
            run('Red', 0, { highlight: 'red', bold: true }), run(' plain', 1),
        ]), lineSpacing: 1.25 }, table, paragraph(2, [run('Next', 0)])],
    } });
    const { editor, byId, document, saves, window } = fixture;
    const [first, protectedBlock] = editor.children;
    assert.equal(protectedBlock.style.lineHeight, '24.25pt');
    assert.equal(protectedBlock.querySelector('span').style.backgroundColor, 'rgb(128, 0, 128)');
    const red = textNode(fixture, first, 'Red');
    const plainText = textNode(fixture, first, ' plain');
    select(fixture, red, 0, plainText, 6);
    assert.equal(byId('text-highlight').dataset.value, 'mixed');
    assert.equal(byId('highlight-options').querySelector('[aria-selected="true"]'), null);
    assert.equal(byId('spacing-value').textContent, '1.25');
    byId('clear-format').click();
    assert.equal(first.querySelector('[style*="background-color"], strong'), null);
    assert.equal(byId('text-highlight').dataset.value, 'none');
    assert.equal(first.style.lineHeight, '1.25');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        { ...paragraph(0, [run('Red', 0, { highlight: 'none' }), run(' plain', 1)]), lineSpacing: 1.25 },
        table,
        paragraph(2, [run('Next', 0)]),
    ]);
    select(fixture, textNode(fixture, first, 'Red'), 0, textNode(fixture, editor, 'Next'), 3);
    assert.equal(byId('text-highlight').disabled, true);
    assert.equal(byId('line-spacing').disabled, true);
    select(fixture, textNode(fixture, first, 'Red'), 1);
    assert.equal(byId('text-highlight').disabled, false);
    protectedBlock.focus();
    const protectedText = textNode(fixture, protectedBlock, 'Protected');
    document.getSelection().setBaseAndExtent(protectedText, 0, protectedText, 3);
    document.dispatchEvent(new window.Event('selectionchange'));
    assert.equal(byId('text-highlight').disabled, true);
    assert.equal(byId('line-spacing').disabled, true);
    select(fixture, textNode(fixture, editor, 'Next'), 2);
    assert.equal(byId('text-highlight').disabled, false);
    assert.equal(byId('line-spacing').disabled, false);
});

test('Word renders every named highlight, including colors outside the palette', async t => {
    const colors = [
        'black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue', 'darkCyan',
        'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray', 'none',
    ];
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [paragraph(0, colors.map((highlight, index) => run(highlight, index, { highlight })))],
    } });
    const { editor, byId } = fixture;
    assert.deepEqual([...editor.querySelectorAll('[style*="background-color"]')].map(span => span.textContent), colors.slice(0, -1));
    const darkBlue = textNode(fixture, editor, 'darkBlue');
    select(fixture, darkBlue, 1);
    assert.equal(byId('text-highlight').style.getPropertyValue('--highlight-color'), '#000080');
    assert.equal(byId('text-highlight').getAttribute('aria-description'), 'dark blue');
    assert.equal(byId('highlight-options').querySelector('[aria-selected="true"]'), null);
});

test('undo after saving a direct highlight removes the property and redo restores the color', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, byId, saves, status } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 3);
    byId('text-highlight').click();
    byId('highlight-green').click();
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[0].runs, [
        run('Fir', 0, { highlight: 'green' }), run('st', 0),
    ]);
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(status(), 'dirty');
    assert.equal(byId('text-highlight').dataset.value, 'none');
    assert.equal(editor.querySelector('[style*="background-color"]'), null);
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs[0].runs, [run('First', 0, { highlight: 'inherit' })]);
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    assert.equal(status(), 'dirty');
    await saveShortcut(fixture);
    assert.deepEqual(saves[2].body.paragraphs[0].runs, [
        run('Fir', 0, { highlight: 'green' }), run('st', 0),
    ]);
});

test('undo after saving a direct highlight restores an explicit No color', async t => {
    const original = paragraph(0, [run('First', 0, { highlight: 'none' })]);
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [original, plain.paragraphs[1]],
    } });
    const { editor, byId, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    byId('text-highlight').click();
    byId('highlight-green').click();
    await saveShortcut(fixture);
    assert.equal(saves[0].body.paragraphs[0].runs[0].highlight, 'green');

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(byId('text-highlight').dataset.value, 'none');
    assert.equal(editor.querySelector('[style*="background-color"]'), null);
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs[0], original);
});

test('typing after Enter in unhighlighted text stays unhighlighted and the new text can be highlighted and cleared', async t => {
    const original = paragraph(0, [run('First', 0, { highlight: 'yellow' }), run(' plain', 1)]);
    const fixture = await openWord(t, { data: { ...plain, paragraphs: [original, plain.paragraphs[1]] } });
    const { editor, document, byId, saves, status } = fixture;
    select(fixture, textNode(fixture, editor, ' plain'), 6);
    press(fixture, editor, 'Enter');
    assert.equal(byId('text-highlight').dataset.value, 'none');
    const newBlock = editor.children[1];
    assert.ok(newBlock.contains(document.getSelection().anchorNode));
    await typeText(fixture, newBlock, 0, 'New text');
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[0].body.paragraphs, [
        original, paragraph(null, [run('New text', null)]), plain.paragraphs[1],
    ]);
    assert.equal(newBlock.querySelector('[style*="background-color"]'), null);

    const added = textNode(fixture, newBlock, 'New text');
    select(fixture, added, 0, added, added.length);
    byId('text-highlight').click();
    byId('highlight-green').click();
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[1].body.paragraphs[1], paragraph(1, [run('New text', 0, { highlight: 'green' })]));
    assert.equal(newBlock.querySelector('[style*="background-color"]').style.backgroundColor, 'rgb(0, 255, 0)');

    byId('text-highlight').click();
    byId('highlight-none').click();
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[2].body.paragraphs[1], paragraph(1, [run('New text', 0, { highlight: 'none' })]));
    assert.equal(newBlock.querySelector('[style*="background-color"]'), null);
});

test('a highlight chosen at the caret is saved only when new text uses it', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, byId, saves, status } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 2);
    byId('text-highlight').click();
    byId('highlight-dark-yellow').click();
    assert.equal(status(), 'saved');
    assert.equal(byId('text-highlight').dataset.value, 'darkYellow');
    await typeText(fixture, first, 2, '!');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[0], paragraph(0, [
        run('Fi', 0), run('!', 0, { highlight: 'darkYellow' }), run('rst', 0),
    ]));
});

test('line spacing applies across a mixed selection and splits preserve the new multiple and highlight', async t => {
    const second = { ...plain.paragraphs[1], lineSpacing: 2 };
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [paragraph(0, [run('First', 0, { highlight: 'darkYellow' })]), second],
    } });
    const { byId, document, editor, saves, status } = fixture;
    const trigger = byId('line-spacing');
    const first = textNode(fixture, editor, 'First');
    const next = textNode(fixture, editor, 'Second');
    select(fixture, first, 2, next, 3);
    assert.equal(byId('spacing-value').textContent, 'Mixed');
    trigger.focus();
    press(fixture, trigger, 'ArrowDown');
    assert.equal(trigger.getAttribute('aria-activedescendant'), 'spacing-single');
    assert.equal(byId('spacing-options').querySelector('[aria-selected="true"]'), null);
    press(fixture, trigger, 'End');
    press(fixture, trigger, 'Escape');
    assert.equal(status(), 'saved');
    press(fixture, trigger, 'Home');
    press(fixture, trigger, 'ArrowDown');
    press(fixture, trigger, 'Enter');
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSec');
    assert.equal(byId('spacing-value').textContent, '1.15');
    assert.deepEqual([...editor.children].map(block => block.style.lineHeight), ['1.15', '1.15']);
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(status(), 'saved');
    assert.deepEqual([...editor.children].map(block => block.style.lineHeight), ['', '2']);
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    select(fixture, textNode(fixture, editor, 'First'), 2);
    press(fixture, editor, 'Enter');
    assert.deepEqual([...editor.children].map(block => block.style.lineHeight), ['1.15', '1.15', '1.15']);
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        { ...paragraph(0, [run('Fi', 0, { highlight: 'darkYellow' })]), lineSpacing: 1.15 },
        { ...paragraph(null, [run('rst', null, { highlight: 'darkYellow' })]), lineSpacing: 1.15 },
        { ...second, lineSpacing: 1.15 },
    ]);
});

test('Word preserves inherited, imported automatic, exact, and minimum spacing across save, undo and redo', async t => {
    const data = {
        ...plain,
        paragraphs: [
            { ...plain.paragraphs[0], lineSpacing: null, lineRule: null, lineTwips: null },
            { ...plain.paragraphs[1], lineSpacing: 1.75 },
            { ...paragraph(2, [run('Exact', 0)]), lineRule: 'exact', lineTwips: 485 },
            { ...paragraph(3, [run('Minimum', 0)]), lineRule: 'atLeast', lineTwips: 485 },
        ],
    };
    const fixture = await openWord(t, { data });
    const { byId, editor, saves, status } = fixture;
    const trigger = byId('line-spacing');
    const spacingValue = byId('spacing-value');
    const first = textNode(fixture, editor, 'First');
    const second = textNode(fixture, editor, 'Second');
    const exact = textNode(fixture, editor, 'Exact');
    const minimum = textNode(fixture, editor, 'Minimum');
    for (const [node, label, description] of [
        [first, 'Inherited', 'Line spacing inherited from the paragraph style'],
        [second, '1.75', 'Imported line spacing, 1.75 lines'],
        [exact, 'Exact', 'Imported line spacing, exactly 24.25 pt'],
        [minimum, 'At least', 'Imported line spacing, at least 24.25 pt'],
    ]) {
        select(fixture, node, 1);
        assert.equal(spacingValue.textContent, label);
        assert.equal(trigger.getAttribute('aria-description'), description);
        assert.equal(trigger.title, description);
        assert.equal(byId('spacing-options').querySelector('[aria-selected="true"]'), null);
    }
    select(fixture, exact, 0, minimum, 7);
    assert.equal(spacingValue.textContent, 'Mixed');
    const heights = () => [...editor.children].map(block => block.style.lineHeight);
    assert.deepEqual(heights(), ['', '1.75', '24.25pt', '24.25pt']);

    await typeText(fixture, first, 5, '!');
    await saveShortcut(fixture);
    const spacing = save => save.body.paragraphs.map(({ lineSpacing, lineRule, lineTwips }) =>
        [lineSpacing, lineRule, lineTwips]);
    const direct = [
        [undefined, undefined, undefined], [1.75, undefined, undefined],
        [undefined, 'exact', 485], [undefined, 'atLeast', 485],
    ];
    assert.deepEqual(spacing(saves[0]), direct);

    select(fixture, textNode(fixture, editor, 'First!'), 0, textNode(fixture, editor, 'Minimum'), 7);
    trigger.click();
    byId('spacing-double').click();
    await saveShortcut(fixture);
    const double = Array.from({ length: 4 }, () => [2, undefined, undefined]);
    assert.deepEqual(spacing(saves[1]), double);
    assert.deepEqual(heights(), ['2', '2', '2', '2']);

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(status(), 'dirty');
    assert.deepEqual(heights(), ['', '1.75', '24.25pt', '24.25pt']);
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(spacing(saves[2]), [[undefined, 'inherit', undefined], ...direct.slice(1)]);

    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(spacing(saves[3]), double);
});

test('splitting a paragraph preserves its imported spacing in both paragraphs', async t => {
    const first = { ...plain.paragraphs[0], lineRule: 'exact', lineTwips: 485 };
    const fixture = await openWord(t, { data: { ...plain, paragraphs: [first, plain.paragraphs[1]] } });
    const { editor, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 2);
    press(fixture, editor, 'Enter');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        { ...first, runs: [run('Fi', 0)] },
        { ...paragraph(null, [run('rst', null)]), lineRule: 'exact', lineTwips: 485 },
        plain.paragraphs[1],
    ]);
});

test('undo uses the server spacing response when deciding whether to clear direct spacing', async t => {
    const fixture = await openWord(t, {
        data: plain,
        beforeSave: number => number === 1 ? Response.json({ ...plain, version: 'server-inherited' }) : undefined,
    });
    const { byId, editor, saves, status } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 1);
    byId('line-spacing').click();
    byId('spacing-double').click();
    await saveShortcut(fixture);
    assert.equal(saves[0].body.paragraphs[0].lineSpacing, 2);

    press(fixture, editor, 'z', { ctrlKey: true });
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.equal(saves[1].body.version, 'server-inherited');
    assert.deepEqual(saves[1].body.paragraphs, plain.paragraphs);
});

test('a toolbar popup defers peer refresh and the refreshed selection reports the new formatting', async t => {
    const fresh = {
        ...collaborative, version: 'peer-formatting',
        paragraphs: [{ ...paragraph(0, [run('First', 0, { highlight: 'cyan' })]), lineSpacing: 1.5 }, plain.paragraphs[1]],
    };
    const fixture = await openWord(t, { data: collaborative, fresh });
    const { editor, byId, document, reads, status } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 1, first, 4);
    const trigger = byId('text-highlight');
    trigger.click();
    await fixture.advance(5000, fresh.version);
    assert.equal(reads.length, 1);
    assert.equal(byId('highlight-options').hidden, false);
    press(fixture, trigger, 'Escape');
    press(fixture, trigger, 'Escape');
    assert.equal(document.activeElement, editor);
    await fixture.advance(5000, fresh.version);
    assert.equal(reads.length, 2);
    assert.equal(status(), 'saved');
    assert.equal(document.getSelection().toString(), 'irs');
    assert.equal(trigger.dataset.value, 'cyan');
    assert.equal(byId('spacing-value').textContent, '1.5');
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

test('ordinary typing updates the word count and outline without scanning all blocks', async t => {
    const data = {
        ...imported,
        revisions: [revision('typing-review', 1, 'insert', 'Preserved', 0)],
        paragraphs: [
            paragraph(0, [run('Body', 0)]),
            imported.paragraphs[1],
            { ...paragraph(2, [run('Heading', 0)]), style: 'heading1' },
            { ...paragraph(3, [run('One', 0)]), list: 'ordered' },
            { ...paragraph(4, [run('Two', 0)]), list: 'ordered' },
        ],
    };
    const fixture = await openWord(t, { data });
    const { editor, byId, document, saves, status } = fixture;
    const [body, protectedBlock, heading, one, two] = editor.children;
    const reviewMark = protectedBlock.querySelector('.revision-insert');
    assert.equal(reviewMark.textContent, 'Preserved');
    const outline = byId('outline-items').querySelector('button');
    let scrolled = false;
    heading.scrollIntoView = () => { scrolled = true; };

    // Observe top-level model walks and comparisons without timing the DOM.
    const model = Object.getPrototypeOf(editor.pmViewDesc.node);
    const { forEach, eq } = model;
    let walks = 0;
    let comparisons = 0;
    const walk = t.mock.method(model, 'forEach', function (visit) {
        if (this.type.name === 'doc') walks++;
        return forEach.call(this, visit);
    });
    const compare = t.mock.method(model, 'eq', function (other) {
        if (this.type.name === 'doc' && this !== other) comparisons++;
        return eq.call(this, other);
    });
    select(fixture, textNode(fixture, heading, 'Heading'), 2);
    await setImmediate();
    assert.equal(walks, 0);
    assert.equal(byId('word-count').value, '7 words');

    // Typing across a formatting boundary requires the guard to normalize the run origins.
    const text = textNode(fixture, body, 'Body');
    select(fixture, text, 4);
    await setImmediate();
    document.querySelector('[data-mark="bold"]').click();
    await typeText(fixture, text, 4, ' new words');
    assert.equal(body.textContent, 'Body new words');
    assert.equal(body.querySelector('strong').textContent, ' new words');
    assert.equal(walks, 0);
    assert.equal(comparisons, 1);
    walk.mock.restore();
    compare.mock.restore();
    assert.equal(status(), 'dirty');
    assert.equal(byId('word-count').value, '9 words');
    assert.equal(byId('outline-items').querySelector('button'), outline);
    assert.equal(editor.children[1], protectedBlock);
    assert.equal(protectedBlock.querySelector('.revision-insert'), reviewMark);
    assert.equal(one.dataset.marker, '1.');
    assert.equal(two.dataset.marker, '2.');
    outline.click();
    assert.equal(scrolled, true);
    assert.equal(document.getSelection().anchorNode.parentElement.closest('h1'), heading);

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(byId('word-count').value, '7 words');
    assert.equal(status(), 'saved');
    press(fixture, editor, 'y', { ctrlKey: true });
    assert.equal(byId('word-count').value, '9 words');
    assert.equal(status(), 'dirty');
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[0].body.paragraphs[0], paragraph(0, [
        run('Body', 0), run(' new words', 0, { bold: true }),
    ]));

    await typeText(fixture, textNode(fixture, heading, 'Heading'), 7, ' changed');
    assert.equal(outline.textContent, 'Heading changed');
    assert.equal(byId('outline-items').querySelector('button'), outline);
    assert.equal(byId('word-count').value, '10 words');

    select(fixture, body, body.childNodes.length);
    press(fixture, editor, 'Enter');
    assert.equal(editor.children[3], heading);
    assert.equal(byId('outline-items').querySelector('button'), outline);
    scrolled = false;
    outline.click();
    assert.equal(scrolled, true);
    assert.equal(document.getSelection().anchorNode.parentElement.closest('h1'), heading);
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
    assert.equal(protectedBlock.querySelector('.find-active'), firstProtectedHit);

    byId('find-next').click();
    assert.equal(byId('find-count').textContent, '3 of 4');
    assert.equal(protectedBlock.querySelectorAll('.find-match')[1].classList.contains('find-active'), true);
    byId('find-next').click();
    assert.equal(last.querySelector('.find-active').textContent, 'hit');
    assert.equal(protectedBlock.querySelector('.find-active'), null);
    byId('replace-text').value = 'updated';
    byId('replace-one').click();
    assert.equal(last.textContent, 'Last updated');
    assert.equal(byId('find-count').textContent, '1 of 3');
    assert.equal(first.querySelector('.find-active').textContent, 'hit');

    byId('find-close').click();
    assert.equal(editor.querySelector('.find-match'), null);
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

test('Word renders read-only layout without sending it with text edits', async t => {
    const drawing = paragraph(1, [], 'Open this document in Word to edit the picture.');
    const picture = {
        dataUrl: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAAAAADRSSBWAAAAC0lEQVR42mOsZwAAAQQAgZPs07IAAAAASUVORK5CYII=',
        width: 144,
        height: 72,
        alt: 'A lake',
        align: 'center',
    };
    const data = {
        ...plain,
        paragraphs: [paragraph(0, [run('First', 0)]), drawing],
        layout: {
            page: {
                width: 595.3, height: 841.9, top: 54, right: 63, bottom: 72, left: 81,
                headerDistance: 24, footerDistance: 30,
            },
            blocks: [
                { paragraph: { before: 6, left: 18, fill: '#eeddff', breakBefore: true } },
                { picture },
            ],
        },
    };
    const fixture = await openWord(t, { data });
    const { document, editor, saves, status } = fixture;
    const [first, protectedBlock] = editor.children;
    assert.equal(first.style.marginTop, '6pt');
    assert.equal(first.style.marginLeft, '18pt');
    assert.equal(first.style.backgroundColor, 'rgb(238, 221, 255)');
    assert.ok(first.hasAttribute('data-page-start'));
    assert.equal(protectedBlock.getAttribute('contenteditable'), 'false');
    assert.equal(protectedBlock.dataset.align, 'center');
    const image = protectedBlock.querySelector('img');
    assert.ok(image);
    assert.equal(image.alt, picture.alt);
    assert.equal(image.src, picture.dataUrl);
    assert.equal(image.style.width, '144pt');
    assert.equal(image.style.aspectRatio, '144/72');

    const pageStyle = document.documentElement.style;
    for (const [name, value] of Object.entries({
        width: '595.3pt', height: '841.9pt', top: '54pt', right: '63pt', bottom: '72pt', left: '81pt',
        header: '24pt', footer: '30pt',
    })) {
        assert.equal(pageStyle.getPropertyValue(`--page-${name}`), value);
    }

    await typeText(fixture, textNode(fixture, first, 'First'), 5, '!');
    await saveShortcut(fixture);

    assert.equal(status(), 'saved');
    assert.equal(saves.length, 1);
    assert.deepEqual(saves[0].body, {
        version: data.version,
        paragraphs: [paragraph(0, [run('First!', 0)]), drawing],
    });
});

const objectPicture = {
    dataUrl: 'data:image/png;base64,AA==', width: 144, height: 72, alt: 'A lake', align: 'center', canEdit: true,
};
const objectTable = {
    columns: [2880],
    rows: [{ cells: [{ paragraphs: [
        { offset: 0, style: 'normal', align: 'left', runs: [run('Editable cell', null)],
            tableParagraph: 0, canEditText: true },
        { offset: 14, style: 'normal', align: 'left', runs: [run('Protected cell', null)] },
        { offset: 29, style: 'normal', align: 'left', runs: [], tableParagraph: 4, picture: { ...objectPicture } },
    ] }] }],
};
const objectDocument = {
    ...reviewable,
    paragraphs: [
        plain.paragraphs[0],
        paragraph(1, [run('Editable cell\nProtected cell\n', null)], 'Read-only in the document text.'),
        paragraph(2, [], 'Read-only in the document text.'),
    ],
    layout: { blocks: [{}, { table: objectTable }, { picture: objectPicture }] },
};

test('Word restores ordered table and standalone pictures on consecutive saves', async t => {
    const data = structuredClone(objectDocument);
    data.imageDigest = 'A'.repeat(64);
    data.layout.blocks[2].picture.dataUrl = 'data:image/png;base64,AQ==';
    const fixture = await openWord(t, {
        data,
        beforeSave(attempt, { headers }) {
            assert.equal(headers['X-CellBridge-Image-Digest'], data.imageDigest);
            const body = structuredClone(data);
            body.version = 'saved-' + attempt;
            const cell = body.layout.blocks[1].table.rows[0].cells[0].paragraphs[2].picture;
            cell.alt = 'Saved picture ' + attempt;
            if (attempt === 1) {
                body.imagesReused = true;
                cell.dataUrl = body.layout.blocks[2].picture.dataUrl = '';
            } else {
                body.imageDigest = 'B'.repeat(64);
                cell.dataUrl = 'data:image/png;base64,Ag==';
            }
            return Response.json(body);
        },
    });
    const { editor, byId } = fixture;
    for (const [attempt, url] of ['data:image/png;base64,AA==', 'data:image/png;base64,Ag=='].entries()) {
        editor.querySelector('img[data-table-paragraph="4"]').click();
        objectField(fixture, 'object-alt', 'Saved picture ' + (attempt + 1));
        byId('object-apply').click();
        await setImmediate();
        assert.equal(byId('object-dialog').open, false, byId('object-error').textContent);
        assert.equal(editor.querySelector('img[data-table-paragraph="4"]').getAttribute('src'), url);
        assert.equal(editor.querySelector('img:not([data-table-paragraph])').getAttribute('src'), 'data:image/png;base64,AQ==');
    }
});

function objectField({ byId, window }, id, value) {
    const field = byId(id);
    field.value = value;
    field.dispatchEvent(new window.Event('input', { bubbles: true }));
}

test('table text applies after flushing an inserted paragraph and uses the remapped source', async t => {
    const fixture = await openWord(t, {
        data: objectDocument,
        objectResponse({ source, text }, current) {
            const layout = structuredClone(current.layout);
            layout.blocks[source].table.rows[0].cells[0].paragraphs[0].runs = [run(text, null)];
            const paragraphs = current.paragraphs.map(item => item.source === source
                ? { ...item, runs: [run(text + '\nProtected cell\n', null)] } : item);
            return { layout, paragraphs };
        },
    });
    const { editor, byId, document, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 5);
    press(fixture, editor, 'Enter');
    const target = editor.querySelector('[data-object-edit="text"]');
    assert.equal(target.tabIndex, 0);
    assert.equal(target.getAttribute('aria-haspopup'), 'dialog');
    target.focus();
    press(fixture, target, ' ');
    assert.equal(byId('object-dialog').open, true);
    assert.equal(document.activeElement, byId('object-text'));
    assert.equal(byId('object-text').value, 'Editable cell');
    assert.equal(byId('object-apply').disabled, true);

    objectField(fixture, 'object-text', 'Updated <cell>\nSecond line');
    byId('object-apply').click();
    await setImmediate();
    assert.deepEqual(saves[1], {
        token: 'token-2',
        body: { version: 'revision-2', objectEdit: { source: 2, tableParagraph: 0, text: 'Updated <cell>\nSecond line' } },
    });
    assert.equal(byId('object-dialog').open, false, byId('object-error').textContent);
    assert.equal(editor.querySelector('[data-object-edit="text"]').textContent, 'Updated <cell>\nSecond line');
    assert.equal(document.activeElement, editor.querySelector('[data-object-edit="text"]'));
    assert.equal(byId('object-edit-status').textContent, 'Table text saved.');
});

test('inline picture properties lock proportions, validate sizes, and target table pictures separately', async t => {
    const fixture = await openWord(t, {
        data: objectDocument,
        objectResponse({ source, tableParagraph, ...properties }, current) {
            const layout = structuredClone(current.layout);
            const block = layout.blocks[source];
            const picture = tableParagraph == null ? block.picture : block.table.rows[0].cells[0].paragraphs[2].picture;
            Object.assign(picture, properties);
            return { layout };
        },
    });
    const { editor, byId, document, saves } = fixture;
    editor.querySelector('img[data-table-paragraph="4"]').click();
    assert.equal(byId('object-title').textContent, 'Picture properties');
    assert.equal(document.activeElement, byId('object-width'));
    assert.equal(byId('object-lock').checked, true);
    objectField(fixture, 'object-width', '0');
    byId('object-apply').click();
    await setImmediate();
    assert.equal(saves.length, 0);
    assert.equal(byId('object-width').validity.rangeUnderflow, true);
    objectField(fixture, 'object-width', '200');
    assert.equal(byId('object-height').value, '100');
    objectField(fixture, 'object-alt', 'An edited description');
    byId('object-apply').click();
    await setImmediate();
    assert.deepEqual(saves[0].body.objectEdit, {
        source: 1, tableParagraph: 4, width: 200, height: 100, alt: 'An edited description',
    });
    assert.equal(editor.querySelector('img[data-table-paragraph="4"]').alt, 'An edited description');

    const standalone = editor.querySelector('img[data-object-edit]:not([data-table-paragraph])');
    standalone.focus();
    press(fixture, standalone, 'Enter');
    byId('object-lock').click();
    objectField(fixture, 'object-height', '90');
    assert.equal(byId('object-width').value, '144');
    byId('object-apply').click();
    await setImmediate();
    assert.deepEqual(saves[1].body.objectEdit, { source: 2, height: 90 });
    assert.equal(editor.querySelector('img[data-object-edit]:not([data-table-paragraph])').style.aspectRatio, '144/90');
});

test('Word exposes only eligible object actions in Editing and requires explicit draft discard', async t => {
    const data = { ...objectDocument, paragraphs: objectDocument.paragraphs.slice(1) };
    const fixture = await openWord(t, { data });
    const { editor, byId, document, window, saves } = fixture;
    const dialog = byId('object-dialog');
    const targets = () => editor.querySelectorAll('[data-object-edit]');
    assert.equal(targets().length, 3);
    assert.equal(editor.querySelectorAll('td p')[1].getAttribute('role'), null);
    for (const mode of ['viewing', 'suggesting']) {
        change(fixture, byId('review-mode'), mode);
        assert.equal(targets().length, 0);
        editor.querySelector('img').click();
        assert.equal(dialog.open, false);
    }
    change(fixture, byId('review-mode'), 'editing');
    assert.equal(targets().length, 3);
    targets()[0].click();
    objectField(fixture, 'object-text', 'Unapplied draft');
    assert.equal(byId('object-cancel').textContent, 'Discard changes');
    dialog.dispatchEvent(new window.Event('cancel', { cancelable: true }));
    assert.equal(dialog.open, true);
    assert.equal(byId('object-text').value, 'Unapplied draft');
    assert.equal(window.dispatchEvent(new window.Event('beforeunload', { cancelable: true })), false);
    byId('object-cancel').click();
    assert.equal(dialog.open, false);
    assert.equal(document.activeElement, targets()[0]);
    assert.equal(targets()[0].textContent, 'Editable cell');
    assert.equal(saves.length, 0);
});

test('an object draft defers peer refresh and stays copyable after a version conflict', async t => {
    const data = { ...objectDocument, presenceScope: collaborative.presenceScope };
    const pending = Promise.withResolvers();
    const fixture = await openWord(t, { data, beforeSave: () => pending.promise });
    const { editor, byId, saves, reads, window } = fixture;
    editor.querySelector('[data-object-edit="text"]').click();
    objectField(fixture, 'object-text', 'Keep this draft');
    await fixture.advance(5000, 'peer-revision');
    assert.equal(reads.length, 1);
    byId('object-apply').click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assert.equal(saves[0].body.version, data.version);
    assert.equal(byId('object-cancel').disabled, true);
    byId('object-dialog').dispatchEvent(new window.Event('cancel', { cancelable: true }));
    assert.equal(byId('object-dialog').open, true);
    pending.resolve(conflictResponse());
    await setImmediate();
    assert.equal(byId('object-dialog').open, true);
    assert.equal(byId('object-text').value, 'Keep this draft');
    assert.equal(byId('object-text').readOnly, false);
    assert.equal(byId('object-apply').disabled, true);
    assert.match(byId('object-error').textContent, /Copy your draft/);
});

test('an object whose layout changed during the text flush needs a fresh target', async t => {
    const changedLayout = structuredClone(objectDocument.layout);
    changedLayout.blocks[1].table.rows[0].cells[0].paragraphs[0].runs = [run('Different target', null)];
    const fixture = await openWord(t, {
        data: objectDocument,
        beforeSave: () => Response.json({
            ...objectDocument, version: 'revision-2', layout: changedLayout,
            paragraphs: [paragraph(0, [run('First!', 0)]), ...objectDocument.paragraphs.slice(1)],
        }),
    });
    const { editor, byId, saves } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    editor.querySelector('[data-object-edit="text"]').click();
    objectField(fixture, 'object-text', 'Keep this draft');
    byId('object-apply').click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assert.ok(saves[0].body.paragraphs);
    assert.equal(byId('object-dialog').open, true);
    assert.equal(byId('object-text').value, 'Keep this draft');
    assert.match(byId('object-error').textContent, /This object changed/);
});

test('Word displays read-only footnotes and follows internal bookmarks without serializing them', async t => {
    const data = {
        ...plain,
        paragraphs: [
            paragraph(0, [run('Editable', 0)]),
            paragraph(1, [run('Jump to summary', null)], 'Protected'),
            paragraph(2, [run('Summary', null)], 'Protected'),
            paragraph(3, [run('Before after', null)], 'Protected'),
        ],
        layout: {
            blocks: [
                {}, { bookmarkLink: 2 }, { bookmark: 2 },
                { footnotes: [{ offset: 6, number: 1, text: '<img src=x> Note' }] },
            ],
        },
    };
    const fixture = await openWord(t, { data });
    const { document, editor, saves } = fixture;
    const [editable, linkBlock, destination, footnote] = editor.children;
    const link = linkBlock.querySelector('a');
    let scroll;
    destination.scrollIntoView = options => { scroll = options.block; };
    const url = document.URL;
    assert.equal(link.getAttribute('href'), '#word-bookmark-2');
    link.click();
    assert.equal(document.activeElement, destination);
    assert.equal(scroll, 'start');
    assert.equal(document.URL, url);
    assert.equal(footnote.getAttribute('contenteditable'), 'false');
    assert.equal(footnote.querySelector('sup').previousSibling.textContent, 'Before');
    assert.equal(footnote.querySelector('sup').nextSibling.textContent, ' after');
    assert.equal(footnote.querySelector('sup').getAttribute('aria-label'), 'Footnote 1');
    assert.equal(footnote.querySelector('[role="note"]').textContent, '1. <img src=x> Note');
    assert.equal(footnote.querySelector('img'), null);

    await typeText(fixture, textNode(fixture, editable, 'Editable'), 8, '!');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body, {
        version: data.version,
        paragraphs: [paragraph(0, [run('Editable!', 0)]), ...data.paragraphs.slice(1)],
    });
});

test('explicit page breaks repeat page fields and preserve tab leaders outside saved text', async t => {
    const data = {
        ...plain,
        paragraphs: [paragraph(0, [run('Page one', 0)]), paragraph(1, [run('Notes\t', 0)])],
        layout: {
            page: {
                width: 612, height: 792, top: 72, bottom: 72, left: 72, right: 72,
                footer: [{ text: 'Page \f of \v', align: 'right' }],
            },
            blocks: [{}, { paragraph: { breakBefore: true, dotLeader: 468 } }],
        },
    };
    const { editor, document } = await openWord(t, { data });
    assert.equal(editor.querySelectorAll('.word-page-gap').length, 1);
    assert.deepEqual([...document.querySelectorAll('.word-footer')].map(e => e.textContent),
        ['Page 1 of 2', 'Page 2 of 2']);
    assert.equal(editor.querySelector('.word-dot-leader').textContent, 'Notes\t');
    assert.equal(editor.textContent, 'Page oneNotes\t');
});
