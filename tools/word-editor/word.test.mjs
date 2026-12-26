import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { Worker } from 'node:worker_threads';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const documentId = '19e24826-d120-4747-9e4b-c67676760c17';
const apiUrl = `/custom/documents/${documentId}`;
const markup = (await readFile(new URL('Word.html', assets), 'utf8'))
    .replaceAll('{{documentId}}', documentId)
    .replaceAll('{{apiUrl}}', apiUrl)
    .replaceAll('{{libraryUrl}}', '/custom/library')
    .replaceAll('{{assets}}', '/custom/assets/v1');
const sessionScript = await readAsset('editor-session.js');
const toolbarScript = await readFile(new URL('editor-toolbar.js', assets), 'utf8');
const menuScript = await readFile(new URL('editor-menu.js', assets), 'utf8');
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
    conflict = false, data = imported, beforeSave, reviewResponse, objectResponse, styleResponse, referrer, fresh, peerCanWrite,
    phone = false, loadToolbar = true, history = false,
} = {}) {
    const { window } = new JSDOM(markup, {
        url: `https://cellbridge.test/custom/edit/${documentId}`,
        referrer,
        runScripts: 'outside-only',
    });
    closeAfterTest(t, window);
    const { document } = window;
    const saves = [];
    const reads = [];
    const presence = [];
    const predecessors = new Map();
    let current = data;
    let peerVersion;
    let online = true;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    if (data.presenceScope) {
        t.mock.timers.enable({ apis: ['setTimeout', 'setInterval'] });
        Object.defineProperty(document, 'visibilityState', { value: 'visible', configurable: true });
    }
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.Element.prototype.getClientRects = function () {
        if (!this.isConnected || this.closest('[hidden], [inert]')) return [];
        return [new window.DOMRect(0, 0, 32, 32)];
    };
    const main = document.querySelector('main');
    let workspaceWidth = phone ? 390 : 1440;
    let resizeWorkspace;
    Object.defineProperty(main, 'clientWidth', { get: () => workspaceWidth });
    window.ResizeObserver = class {
        constructor(callback) { this.callback = callback; }
        observe(node) { if (node === main) resizeWorkspace = this.callback; }
    };
    // jsdom does not implement a dialog's top layer or default Escape action.
    window.HTMLDialogElement.prototype.showModal ??= function () { this.open = true; };
    window.HTMLDialogElement.prototype.close ??= function () { this.open = false; };
    window.TextEncoder = TextEncoder;
    window.Range.prototype.getBoundingClientRect = () => new window.DOMRect();
    window.Range.prototype.getClientRects = () => [];
    // jsdom has no layout or scrolling. Navigation tests supply their own scroll spy.
    window.scrollBy = () => {};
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
        if (body.restore) {
            update = predecessors.get(body.restore);
            assert.ok(update, 'A paragraph save cannot be restored');
        } else if (body.review) {
            assert.ok(reviewResponse, 'Unexpected review request');
            update = await reviewResponse(body.review, current);
        } else if (body.styleEdit) {
            assert.ok(styleResponse, 'Unexpected style request');
            update = await styleResponse(body.styleEdit, current);
        } else if (body.objectEdit) {
            assert.ok(objectResponse, 'Unexpected object request');
            update = await objectResponse(body.objectEdit, current);
        } else {
            update = {
                paragraphs: body.paragraphs.map((block, source) => {
                    if (block.readOnly) return { ...block, source };
                    const before = current.paragraphs.find(paragraph => paragraph.source === (block.source ?? block.splitFrom));
                    const { lineSpacing, lineRule, lineTwips, settings, splitFrom, ...paragraph } = block;
                    const { lineSpacing: previousMultiple, lineRule: previousRule, lineTwips: previousTwips } = before ?? {};
                    const spacing = lineSpacing != null ? { lineSpacing }
                        : lineRule === 'inherit' ? {}
                        : lineRule != null ? { lineRule, lineTwips }
                        : { lineSpacing: previousMultiple, lineRule: previousRule, lineTwips: previousTwips };
                    return {
                        ...paragraph, ...spacing, source,
                        settings: settings == null ? before?.settings : Object.keys(settings).length ? settings : undefined,
                        runs: block.runs.map((entry, sourceRun) => {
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
                blocks: body.paragraphs.map(block => current.layout.blocks[block.source ?? block.splitFrom] ?? {}),
            };
        }
        const proof = history && (!body.paragraphs || body.history) ? `proof-${revision}` : undefined;
        if (proof && !body.paragraphs) predecessors.set(proof, current);
        current = {
            ...current,
            ...update,
            history: proof,
            version: `revision-${revision}`,
            csrfToken: `token-${revision}`,
        };
        return Response.json(current);
    };

    window.eval(sessionScript);
    window.eval(menuScript);
    if (loadToolbar) window.eval(toolbarScript);
    window.eval(script.text);
    await setImmediate();
    const byId = id => document.getElementById(id);
    const status = () => byId('save-status').dataset.state;
    if (data.canEdit) assert.equal(status(), 'saved', byId('notice-text').textContent);
    const editor = document.querySelector('#editor [role="textbox"]');
    assert.ok(editor);
    return {
        window, document, byId, editor, reads, saves, status, presence,
        resizeEditor(width) {
            workspaceWidth = width;
            resizeWorkspace();
        },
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

async function typeText(fixture, node, offset, text, { isComposing = false } = {}) {
    const { window, document, editor } = fixture;
    const input = { inputType: isComposing ? 'insertCompositionText' : 'insertText', data: text, bubbles: true, isComposing };
    select(fixture, node, offset);
    if (editor.dispatchEvent(new window.InputEvent('beforeinput', { ...input, cancelable: !isComposing }))) {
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

test('Word keeps an immediate keyboard jump to the beginning after focus', async t => {
    const fixture = await openWord(t);
    const { editor, document } = fixture;
    const first = textNode(fixture, editor, 'Alpha');
    const selection = document.getSelection();
    select(fixture, first, 3);
    editor.blur();
    editor.focus();
    press(fixture, editor, 'Home');
    assert.equal(selection.focusNode, first);
    assert.equal(selection.focusOffset, 0);
    const last = textNode(fixture, editor, 'Next paragraph');
    select(fixture, last, 3);
    editor.blur();
    editor.focus();
    press(fixture, editor, 'Home', { ctrlKey: true });
    assert.equal(selection.focusNode, first);
    assert.equal(selection.focusOffset, 0);
    press(fixture, editor, 'End', { ctrlKey: true });
    assert.equal(selection.focusNode, last);
    assert.equal(selection.focusOffset, last.length);
});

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
            const comment = fixture.byId('add-comment');
            assert.equal(comment.hidden, false);
            assert.equal(comment.disabled, paragraphs.every(block => block.readOnly));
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

test('a peer refresh dismisses an open table menu and blocks its old actions', async t => {
    const table = {
        canEditStructure: true, columns: [1000],
        rows: [{ cells: [{ rowSpan: 1, colSpan: 1, paragraphs: [{
            offset: 0, tableParagraph: 0, runs: [run('Original cell', null)], canEditText: true,
        }] }] }],
    };
    const data = {
        ...collaborative,
        paragraphs: [collaborative.paragraphs[0], paragraph(1, [run('Original cell', null)], 'Table')],
        layout: { blocks: [{}, { table }] },
    };
    const fresh = {
        ...data,
        version: peerRevision.version,
        paragraphs: [peerRevision.paragraphs[0], ...data.paragraphs.map(block => ({ ...block, source: block.source + 1 }))],
        layout: { blocks: [{}, {}, { table }] },
    };
    const fixture = await openWord(t, { data, fresh });
    const { editor, byId, saves } = fixture;
    const original = editor.querySelector('[data-object-edit="text"]');
    original.focus();
    press(fixture, original, 'ContextMenu');
    const oldAction = byId('word-object-menu').querySelector('[aria-label="Edit cell text"]');
    await fixture.advance(5000, fresh.version);
    assert.equal(byId('word-object-menu'), null);
    assert.equal(original.isConnected, false);
    oldAction.click();
    assert.equal(byId('word-cell-edit').hidden, true);
    assert.deepEqual(saves, []);

    const current = editor.children[2].querySelector('[data-object-edit="text"]');
    current.focus();
    press(fixture, current, 'ContextMenu');
    byId('word-object-menu').querySelector('[aria-label="Edit cell text"]').click();
    assert.equal(byId('word-cell-text').value, 'Original cell');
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
    const filter = byId('review-filter');
    assert.equal(filter.value, 'changes');
    assert.deepEqual([...filter.options].map(option => option.textContent), [
        'Changes (2)', 'Open comments (1)', 'All comments (1)',
    ]);
    assert.equal(byId('review-items').querySelector('[data-comment-id]'), null);
    assert.equal(position.hidden, true);
    assert.equal(position.textContent, '');
    next.focus();
    next.click();
    assert.equal(current().dataset.source, '0');
    assert.equal(position.hidden, false);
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
    editor.firstElementChild.querySelector('[data-comment-id]').click();
    const note = reviewItem(fixture, 'comment', '3');
    assert.equal(document.activeElement, note);
    assert.equal(filter.value, 'open');
    assert.equal(next.getAttribute('aria-label'), 'Next thread');
    assert.equal(position.textContent, '1 of 1');
    assert.equal(byId('review-items').querySelector('[data-revision-id]'), null);
    reviewAction(fixture, 'comment', '3', 'reply');
    draftText(fixture, 'Draft reply');
    assert.equal(previous.getAttribute('aria-disabled'), 'true');
    assert.equal(next.getAttribute('aria-disabled'), 'true');
    assert.equal(filter.disabled, true);
    next.click();
    change(fixture, filter, 'changes');
    editor.firstElementChild.querySelector('[data-revision-id]').click();
    assert.equal(filter.value, 'open');
    assert.equal(current(), note);
    assert.equal(document.activeElement, byId('review-text'));
    assert.equal(byId('review-text').value, 'Draft reply');
    byId('review-cancel').click();
    assert.equal(document.activeElement, note.querySelector('[data-review-action="reply"]'));
    editor.firstElementChild.querySelector('[data-revision-id]').click();
    assert.equal(filter.value, 'changes');
    assert.equal(next.getAttribute('aria-label'), 'Next change');

    change(fixture, byId('review-mode'), 'viewing');
    byId('review-toggle').click();
    next.click();
    assert.equal(current().dataset.source, '1');
    assert.equal(position.textContent, '2 of 2');
    assert.deepEqual(locations.at(-1), [editor.lastElementChild, 'center']);
    assert.equal(current().querySelector('[data-review-action]'), null);
    assert.deepEqual(saves, []);
});

test('comment navigation counts threads, keeps replies together, and targets their root marker', async t => {
    const first = comment('1', 0, 'First thread', 0, 3);
    const reply = comment('2', 0, 'Reply', 0, 3, first.id);
    const nested = comment('3', 0, 'Nested reply', 0, 3, reply.id);
    const resolved = { ...comment('4', 0, 'Resolved thread', 3, 2), resolved: true };
    const last = comment('5', 1, 'Last thread', 0, 6);
    const paragraphs = plain.paragraphs.map(block => paragraph(block.source, block.runs, 'Reviewed.'));
    const resolving = Promise.withResolvers();
    const fixture = await openWord(t, {
        data: { ...reviewable, paragraphs, comments: [last, resolved, nested, first, reply] },
        reviewResponse: async ({ kind, id }, data) => {
            assert.equal(kind, 'resolve');
            assert.equal(id, first.id);
            await resolving.promise;
            return { comments: data.comments.map(item =>
                item.id === last.id ? item : { ...item, resolved: true }) };
        },
    });
    const { byId, editor, document, window } = fixture;
    const filter = byId('review-filter');
    const next = byId('review-next');
    const position = byId('review-position');
    const cards = () => [...byId('review-items').children].map(card => card.dataset.commentId);
    const current = () => byId('review-items').querySelector('[aria-current="true"]');
    const locations = [];
    window.HTMLElement.prototype.scrollIntoView = function () {
        if (editor.contains(this)) locations.push(this.dataset.commentId);
    };

    assert.equal(filter.value, 'open');
    assert.deepEqual([...filter.options].map(option => option.textContent), [
        'Changes (0)', 'Open comments (2)', 'All comments (3)',
    ]);
    assert.deepEqual(cards(), [first.id, reply.id, nested.id, last.id]);
    assert.equal(position.hidden, true);
    byId('review-previous').click();
    assert.equal(current().dataset.commentId, last.id);
    assert.equal(position.textContent, '2 of 2');
    const nestedCard = reviewItem(fixture, 'comment', nested.id);
    nestedCard.querySelector('.review-jump').click();
    assert.equal(current(), nestedCard);
    assert.equal(position.textContent, '1 of 2');
    assert.equal(locations.at(-1), first.id);
    next.focus();
    next.click();
    assert.equal(document.activeElement, next);
    assert.equal(current().dataset.commentId, last.id);
    assert.equal(position.textContent, '2 of 2');
    assert.equal(locations.at(-1), last.id);

    filter.focus();
    change(fixture, filter, 'all');
    assert.equal(document.activeElement, filter);
    assert.equal(current().dataset.commentId, last.id);
    assert.equal(position.textContent, '3 of 3');
    assert.deepEqual(cards(), [first.id, reply.id, nested.id, resolved.id, last.id]);
    change(fixture, filter, 'open');
    editor.querySelector(`[data-comment-id="${resolved.id}"]`).click();
    assert.equal(filter.value, 'all');
    assert.equal(current().dataset.commentId, resolved.id);
    assert.equal(document.activeElement, current());
    assert.equal(position.textContent, '2 of 3');

    change(fixture, filter, 'open');
    reviewAction(fixture, 'comment', first.id, 'resolve');
    assert.equal(filter.disabled, true);
    assert.equal(next.getAttribute('aria-disabled'), 'true');
    resolving.resolve();
    await setImmediate();
    assert.equal(filter.disabled, false);
    assert.equal(filter.value, 'open');
    assert.deepEqual(cards(), [last.id]);
    assert.equal(current().dataset.commentId, last.id);
    assert.equal(document.activeElement, current());
    assert.equal(position.textContent, '1 of 1');
    change(fixture, filter, 'all');
    assert.deepEqual(cards(), [first.id, reply.id, nested.id, resolved.id, last.id]);
});

test('deleting a reply or comment saves immediately without a confirmation', async t => {
    const root = comment('1', 0, 'Root comment', 0, 3);
    const reply = comment('2', 0, 'Reply', 0, 3, root.id);
    const fixture = await openWord(t, {
        data: { ...reviewable, comments: [root, reply] },
        reviewResponse: ({ id }, data) => ({ comments: data.comments.filter(item => item.id !== id) }),
    });
    fixture.window.confirm = () => assert.fail('Unexpected confirmation');
    for (const [index, item] of [reply, root].entries()) {
        reviewAction(fixture, 'comment', item.id, 'deleteComment');
        await setImmediate();
        assertReviewSave(fixture, index + 1, { kind: 'deleteComment', id: item.id, source: 0 });
    }
});

test('a peer refresh keeps a selected reply and its focus when the source index moves', async t => {
    const root = { ...comment('1', 1, 'Resolved thread', 0, 6), resolved: true };
    const reply = { ...comment('2', 1, 'Reply', 0, 6, root.id), resolved: true };
    const data = {
        ...collaborative,
        paragraphs: [plain.paragraphs[0], paragraph(1, plain.paragraphs[1].runs, 'Reviewed.')],
        comments: [root, reply],
    };
    const fresh = {
        ...data,
        version: peerRevision.version,
        paragraphs: [...peerRevision.paragraphs.slice(0, 2), { ...data.paragraphs[1], source: 2 }],
        comments: [root, reply].map(item => ({ ...item, source: 2 })),
    };
    const fixture = await openWord(t, { data, fresh });
    const { byId, document } = fixture;
    const jump = () => reviewItem(fixture, 'comment', reply.id).querySelector('.review-jump');
    assert.equal(byId('review-filter').value, 'all');
    jump().click();
    jump().focus();
    byId('review-content').scrollTop = 34;
    await fixture.advance(5000, fresh.version);
    assert.equal(document.activeElement, jump());
    assert.equal(jump().closest('.review-card').dataset.source, '2');
    assert.equal(jump().closest('.review-card').getAttribute('aria-current'), 'true');
    assert.equal(byId('review-filter').value, 'all');
    assert.equal(byId('review-position').textContent, '1 of 1');
    assert.equal(byId('review-content').scrollTop, 34);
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
        assert.equal(current?.dataset.revisionId, nextId);
        assert.equal(document.activeElement, current);
        assert.equal(locations.at(-1), nextId);
    }

    await decide(paragraphBreak.id, 'accept', joined.id, '2 of 3');
    await decide(shifted.id, 'reject', joined.id, '2 of 2');
    await decide(joined.id, 'reject', earlier.id, '1 of 1');
    reviewAction(fixture, 'revision', earlier.id, 'accept');
    await setImmediate();
    assert.equal(byId('review-filter').value, 'open');
    assert.equal(position.textContent, '1 of 1');
    assert.equal(document.activeElement, reviewItem(fixture, 'comment', note.id));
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
    const data = { ...imported, canReview: true, revisions: [], comments: [], layout: { blocks: [{}, {}, { bookmark: 2 }] } };
    const fixture = await openWord(t, { data });
    const { editor, byId, saves } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    const first = textNode(fixture, editor, 'Alpha');
    const next = textNode(fixture, editor, 'Next paragraph');
    select(fixture, first, 0, next, 4);
    pasteSuggestion(fixture, 'Crossing a protected block');
    assert.equal(editor.querySelector('#suggest-actions'), null);
    await typeText(fixture, next, 0, 'Inside a bookmark');
    assert.match(byId('notice-text').textContent, /bookmarked text/);
    assert.equal(editor.lastElementChild.textContent, 'Next paragraph');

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

const bookmarkedReview = {
    ...reviewable,
    paragraphs: [plain.paragraphs[0], { ...plain.paragraphs[1], style: 'heading1' }],
    layout: { blocks: [{}, { bookmark: 1 }] },
};

test('suggestions protect the changed range while allowing an unchanged bookmarked paragraph', async t => {
    const fixture = await openWord(t, {
        data: bookmarkedReview,
        reviewResponse: () => ({ paragraphs: [paragraph(0, [run('New', 0)]), bookmarkedReview.paragraphs[1]] }),
    });
    const { editor, byId } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    const first = textNode(fixture, editor, 'First');
    const second = textNode(fixture, editor, 'Second');
    select(fixture, first, 5);
    press(fixture, editor, 'Delete');
    assert.match(byId('notice-text').textContent, /bookmarked text/);
    assert.equal(editor.querySelector('#suggest-actions'), null);
    select(fixture, first, 0, second, 6);
    pasteSuggestion(fixture, 'New\nChanged');
    assert.match(byId('notice-text').textContent, /bookmarked text/);
    assert.equal(editor.querySelector('#suggest-actions'), null);
    pasteSuggestion(fixture, 'New\nSecond');
    assert.equal(editor.querySelector('.suggest-insert')?.textContent, 'New');
    assert.equal(editor.querySelector('h1#word-bookmark-1')?.textContent, 'Second');
    select(fixture, textNode(fixture, editor, 'Second'), 3);
    pasteSuggestion(fixture, 'Blocked');
    assert.match(byId('notice-text').textContent, /bookmarked text/);
    assert.equal(editor.querySelector('.suggest-insert')?.textContent, 'New');
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(byId('suggest-submit').disabled, true);
    press(fixture, editor, 'y', { ctrlKey: true });
    assert.equal(editor.querySelector('h1#word-bookmark-1')?.textContent, 'Second');
    byId('suggest-submit').click();
    await setImmediate();
    assertReviewSave(fixture, 1, {
        kind: 'suggest', source: 0, start: 0, endSource: 0, end: 5, replacementParagraphs: ['New'],
    });
});

test('a pasted paragraph starting with the next bookmarked heading is inserted before it', async t => {
    const fixture = await openWord(t, {
        data: bookmarkedReview,
        reviewResponse: () => ({
            paragraphs: [plain.paragraphs[0], paragraph(1, [run('Second notes', 0)]), { ...bookmarkedReview.paragraphs[1], source: 2 }],
            layout: { blocks: [{}, {}, { bookmark: 2 }] },
        }),
    });
    const { editor, byId, document } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    select(fixture, textNode(fixture, editor, 'First'), 0, textNode(fixture, editor, 'Second'), 6);
    pasteSuggestion(fixture, 'First\nSecond notes\nSecond');
    assert.equal(editor.querySelector('p .suggest-insert:not(ins)')?.textContent, 'Second notes');
    const heading = editor.querySelector('h1#word-bookmark-1');
    assert.equal(heading?.textContent, 'Second');
    heading.scrollIntoView = () => {};
    byId('outline-items').querySelector('button').click();
    assert.ok(heading.contains(document.getSelection().anchorNode));
    byId('suggest-submit').click();
    await setImmediate();
    assertReviewSave(fixture, 1, {
        kind: 'suggest', source: 0, start: 5, endSource: 0, end: 5, replacementParagraphs: ['', 'Second notes'],
    });
});

test('later draft edits stay on the original side of a bookmark even when the new text repeats its heading', async t => {
    const body = (source, text) => paragraph(source, [run(text, 0)]);
    const fixture = await openWord(t, {
        data: { ...bookmarkedReview, paragraphs: [...bookmarkedReview.paragraphs, body(2, 'Third')] },
        reviewResponse: () => ({ paragraphs: [...bookmarkedReview.paragraphs, body(2, 'Second'), body(3, 'Third')] }),
    });
    const { editor, byId } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    select(fixture, textNode(fixture, editor, 'First'), 0, textNode(fixture, editor, 'Third'), 5);
    pasteSuggestion(fixture, 'First\nSecond\nOther');
    const other = textNode(fixture, editor, 'Other');
    select(fixture, other, 0, other, other.length);
    pasteSuggestion(fixture, 'Second\nThird');
    const heading = editor.querySelector('h1#word-bookmark-1');
    assert.equal(heading.textContent, 'Second');
    assert.equal(heading.querySelectorAll('.suggest-insert').length, 0);
    assert.equal(heading.nextElementSibling.querySelector('.suggest-insert').textContent, 'Second');
    select(fixture, heading.firstChild, 0);
    pasteSuggestion(fixture, 'Blocked');
    assert.equal(heading.textContent, 'Second');
    assert.match(byId('notice-text').textContent, /bookmarked text/);
    byId('suggest-submit').click();
    await setImmediate();
    assertReviewSave(fixture, 1, {
        kind: 'suggest', source: 2, start: 0, endSource: 2, end: 0, replacementParagraphs: ['Second', ''],
    });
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
    assert.equal(byId('review-summary').hidden, true);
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
    assert.equal(byId('review-filter').value, 'all');
    assert.equal(byId('review-position').textContent, '1 of 1');
    assert.equal(document.activeElement, reviewItem(fixture, 'comment', '41'));
    reviewAction(fixture, 'comment', '41', 'reopen');
    await setImmediate();
    assertReviewSave(fixture, 4, { kind: 'reopen', id: '41', source: 1 });
    reviewAction(fixture, 'comment', '41', 'deleteComment');
    await setImmediate();
    assertReviewSave(fixture, 5, { kind: 'deleteComment', id: '41', source: 1 });
    assert.equal(byId('review-panel').querySelector('[data-comment-id]'), null);
    assert.equal(byId('review-navigation').hidden, true);
    assert.equal(byId('review-summary').textContent, 'No changes or comments.');
    assert.deepEqual(anchors(), []);
    assert.equal(editor.lastElementChild.textContent, 'x😀 word');
    assert.equal(saves.length, 5);
});

test('adding a comment while reviewing changes selects the new thread after save', async t => {
    const inserted = revision('1', 0, 'insert', 'First', 0);
    const root = comment('1', 1, 'New comment', 0, 6);
    const paragraphs = [paragraph(0, plain.paragraphs[0].runs, 'Reviewed.'), plain.paragraphs[1]];
    const fixture = await openWord(t, {
        data: { ...reviewable, paragraphs, revisions: [inserted] },
        reviewResponse: () => ({
            paragraphs: [paragraphs[0], paragraph(1, paragraphs[1].runs, 'Reviewed.')],
            comments: [root],
        }),
    });
    const { editor, byId, document } = fixture;
    const filter = byId('review-filter');
    assert.equal(filter.value, 'changes');
    select(fixture, textNode(fixture, editor, 'Second'), 0);
    byId('add-comment').click();
    draftText(fixture, root.text);
    assert.equal(filter.disabled, true);
    assert.equal(byId('review-close').disabled, false);
    await submitReview(fixture);

    assertReviewSave(fixture, 1, { kind: 'comment', source: 1, start: 0, length: 6, text: root.text });
    assert.equal(filter.value, 'open');
    assert.equal(byId('review-form').hidden, true);
    const thread = reviewItem(fixture, 'comment', root.id);
    assert.equal(thread.getAttribute('aria-current'), 'true');
    assert.equal(document.activeElement, thread);
    change(fixture, filter, 'changes');
    assert.ok(reviewItem(fixture, 'revision', inserted.id));
});

for (const mode of ['editing', 'suggesting']) {
    test(`closing, cancelling and posting comments preserve ${mode} mode`, async t => {
        const opening = plain.paragraphs[0];
        const root = comment('1', 0, 'Check this paragraph', 0, 5);
        const fixture = await openWord(t, {
            data: { ...reviewable, paragraphs: [opening] },
            reviewResponse: () => ({
                canEdit: false,
                paragraphs: [paragraph(0, opening.runs, 'This paragraph contains comments.')],
                comments: [root],
            }),
        });
        const { editor, byId, document, saves } = fixture;
        const add = byId('add-comment');
        const close = byId('review-close');
        const panel = byId('review-panel');
        const form = byId('review-form');
        const input = byId('review-text');
        const toggle = byId('review-toggle');
        const modes = byId('review-mode');
        if (mode === 'suggesting') change(fixture, modes, mode);
        select(fixture, textNode(fixture, editor, 'First'), 2);
        press(fixture, editor, 'm', { ctrlKey: true, altKey: true });
        assert.equal(editor.getAttribute('contenteditable'), 'true');
        assert.equal(modes.disabled, false);
        assert.equal(document.activeElement, input);
        assert.equal(close.disabled, false);
        close.click();
        assert.equal(panel.hidden, true);
        assert.equal(form.hidden, true);
        assert.equal(document.activeElement, toggle);

        add.click();
        draftText(fixture, 'Retain this text');
        close.click();
        assert.equal(byId('save-status').textContent, 'Draft');
        assert.equal(panel.hidden, true);
        assert.equal(toggle.hasAttribute('data-draft'), true);
        assert.equal(editor.getAttribute('contenteditable'), 'true');
        assert.equal(modes.value, mode);
        toggle.click();
        assert.equal(input.value, 'Retain this text');
        assert.equal(document.activeElement, input);
        press(fixture, input, 'Escape');
        assert.equal(panel.hidden, true);
        add.click();
        assert.equal(input.value, 'Retain this text');
        byId('review-cancel').click();
        assert.equal(byId('save-status').textContent, 'Saved');
        assert.equal(form.hidden, true);
        assert.equal(input.value, '');
        assert.equal(document.activeElement, add);
        assert.equal(modes.value, mode);
        assert.deepEqual(saves, []);

        add.click();
        draftText(fixture, root.text);
        await submitReview(fixture);
        assertReviewSave(fixture, 1, { kind: 'comment', source: 0, start: 0, length: 5, text: root.text });
        assert.equal(document.body.dataset.mode, mode);
        assert.equal(modes.value, mode);
        assert.equal(modes.options[0].disabled, false);
        assert.ok(editor.querySelector('[data-comment-id="1"]'));
        assert.equal(form.hidden, true);
    });
}

test('edits made while composing a comment are saved before posting and preserve its selected anchor', async t => {
    const root = comment('1', 0, 'Check this phrase', 5, 4);
    const fixture = await openWord(t, {
        data: reviewable,
        reviewResponse: (_, current) => ({
            paragraphs: [paragraph(0, current.paragraphs[0].runs, 'This paragraph contains comments.'), current.paragraphs[1]],
            comments: [root],
        }),
    });
    const { editor, byId, saves } = fixture;
    const text = textNode(fixture, editor, 'First');
    select(fixture, text, 1, text, 5);
    byId('add-comment').click();
    draftText(fixture, root.text);
    pasteSuggestion(fixture, 'ork');
    assert.equal(byId('review-submit').disabled, true);
    assert.match(byId('review-draft-note').textContent, /anchor changed/i);
    assert.equal(byId('review-text').value, root.text);
    byId('undo').click();
    await typeText(fixture, textNode(fixture, editor, 'First'), 0, 'New ');
    assert.equal(editor.firstElementChild.textContent, 'New First');
    await submitReview(fixture);
    assert.equal(saves.length, 2);
    assert.equal(saves[0].body.paragraphs[0].runs.map(run => run.text).join(''), 'New First');
    assertReviewSave(fixture, 2, { kind: 'comment', source: 0, start: 5, length: 4, text: root.text });
    assert.equal(editor.querySelector('[data-comment-id="1"]').textContent, 'irst');
});

test('a pending suggestion or Viewing mode pauses comment submission without losing the draft', async t => {
    const fixture = await openWord(t, { data: reviewable });
    const { editor, byId, saves } = fixture;
    const modes = byId('review-mode');
    change(fixture, modes, 'suggesting');
    byId('add-comment').click();
    draftText(fixture, 'Retain this text');
    byId('review-close').click();
    await typeText(fixture, textNode(fixture, editor, 'Second'), 6, '!');
    byId('review-toggle').click();
    assert.equal(byId('review-submit').disabled, true);
    assert.match(byId('review-draft-note').textContent, /submit or cancel the suggestion/i);
    byId('suggest-cancel').click();
    assert.equal(byId('review-submit').disabled, false);
    change(fixture, modes, 'viewing');
    assert.equal(byId('add-comment').disabled, true);
    byId('review-toggle').click();
    assert.equal(byId('review-text').readOnly, true);
    assert.equal(byId('review-text').value, 'Retain this text');
    assert.equal(byId('review-submit').disabled, true);
    change(fixture, modes, 'suggesting');
    assert.equal(byId('review-text').readOnly, false);
    assert.equal(byId('review-submit').disabled, false);
    assert.deepEqual(saves, []);
});

for (const status of [423, 409]) {
    test(`a comment save returning ${status} keeps the draft after closing`, async t => {
        const root = comment('1', 0, 'Try again', 0, 5);
        const fixture = await openWord(t, {
            data: reviewable,
            beforeSave: number => number === 1 ? Response.json({ error: 'Could not post.' }, { status }) : undefined,
            reviewResponse: () => ({ comments: [root] }),
        });
        const { byId, editor, saves } = fixture;
        select(fixture, textNode(fixture, editor, 'First'), 1);
        byId('add-comment').click();
        draftText(fixture, root.text);
        await submitReview(fixture);
        byId('review-close').click();
        assert.equal(byId('review-panel').hidden, true);
        byId('review-toggle').click();
        assert.equal(byId('review-text').value, root.text);
        assert.equal(byId('review-mode').value, 'editing');
        if (status === 423) {
            assert.match(byId('notice-text').textContent, /locked/i);
            await submitReview(fixture);
            assert.equal(saves.length, 2);
            assert.equal(byId('review-form').hidden, true);
        } else {
            assert.match(byId('notice-text').textContent, /copy the review draft/i);
            assert.equal(byId('review-submit').disabled, true);
            byId('review-submit').click();
            assert.equal(saves.length, 1);
        }
    });
}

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
    const changeCard = reviewItem(fixture, 'revision', inserted.id);
    change(fixture, byId('review-filter'), 'open');
    const items = [changeCard, reviewItem(fixture, 'comment', '41')];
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

function wordCommands({ window, document }) {
    const detail = { items: [], suggested: [], origin: document.activeElement };
    document.dispatchEvent(new window.CustomEvent('editorcommands', { detail }));
    return detail;
}

test('Word commands follow the live outline and move the caret without changing unsaved text', async t => {
    const data = { ...plain, paragraphs: [
        plain.paragraphs[0], { ...plain.paragraphs[1], style: 'heading2' },
        { ...paragraph(2, [run('Second', null)], 'Protected'), style: 'heading3' },
    ] };
    const fixture = await openWord(t, { data });
    const { editor, document, byId, saves } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'Second'), 6, ' title');
    const result = wordCommands(fixture);
    const headings = result.items.filter(item => item.navigate && item.icon === 'heading');
    assert.deepEqual(headings.map(item => item.label), ['Second title', 'Second']);
    assert.match(headings[0].description, /Heading 2.*Paragraph 2/);
    assert.notEqual(headings[0].id, headings[1].id);
    let scrolled;
    editor.querySelector('h2').scrollIntoView = ({ block }) => { scrolled = block; };
    byId('find-toggle').focus();
    headings[0].run();
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().anchorNode.parentElement.closest('h2'), editor.querySelector('h2'));
    assert.equal(document.getSelection().anchorOffset, 0);
    assert.equal(scrolled, 'start');
    editor.querySelector('h3').scrollIntoView = () => {};
    headings[1].run();
    assert.equal(document.activeElement, editor.querySelector('h3'));
    assert.match(wordCommands(fixture).reason(byId('word-link')), /editable paragraph/);
    assert.equal(editor.querySelector('h2').textContent, 'Second title');
    assert.equal(fixture.status(), 'dirty');
    assert.deepEqual(saves, []);
});

test('Word commands navigate read-only headings, footnotes and comment threads', async t => {
    const data = { ...reviewable, canEdit: false, canReview: false, paragraphs: [
        { ...plain.paragraphs[0], style: 'heading1' },
        paragraph(1, [run('Second', null)], 'Protected'), paragraph(2, [run('Notes', null)], 'Protected'),
    ], comments: [comment('17', 1, 'Check this', 0, 3)],
    layout: { blocks: [{}, {}, { footnotes: [{ offset: 2, number: '1', text: 'Source' }] }] } };
    const fixture = await openWord(t, { data });
    const { byId, window, document, editor, saves } = fixture;
    const { items, reason } = wordCommands(fixture);
    assert.match(reason(byId('word-link')), /read-only/);
    assert.equal(byId('word-edit-header').disabled, true);
    let scrolled;
    window.HTMLElement.prototype.scrollIntoView = function () { scrolled = this; };
    byId('find-toggle').focus();
    items.find(item => item.navigate && item.label === 'First').run();
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().anchorNode.parentElement.closest('h1'), editor.querySelector('h1'));
    assert.equal(scrolled, editor.querySelector('h1'));
    items.find(item => item.navigate && item.label === 'Footnote 1').run();
    assert.equal(scrolled, editor.querySelector('.word-footnote'));
    assert.equal(document.activeElement, editor.lastElementChild);
    items.find(item => item.navigate && item.label.includes('Check this')).run();
    assert.equal(byId('review-panel').hidden, false);
    assert.equal(document.activeElement, reviewItem(fixture, 'comment', '17'));
    assert.deepEqual(saves, []);
});

test('Word updates hyperlink hints and keeps selected text when the keyboard scheme changes', async t => {
    const fixture = await openWord(t);
    const { editor, document, window, byId } = fixture;
    const start = textNode(fixture, editor, 'Alpha');
    select(fixture, start, 1, start, 4);
    const { items, suggested } = wordCommands(fixture);
    assert.ok(suggested.includes(byId('word-link')));
    assert.equal(items.some(item => item.id === 'word-link'), false);
    window.CellBridgeCommands = {
        linkShortcut: { label: 'Ctrl+Shift+K', aria: 'Control+Shift+k Meta+Shift+k' },
        isLinkShortcut: event => event.key.toLowerCase() === 'k' && event.ctrlKey && event.shiftKey,
    };
    document.dispatchEvent(new window.Event('editorcommandschemechange'));
    assert.match(byId('editor-help').textContent, /Ctrl\+Shift\+K/);
    assert.match(byId('word-link').title, /Ctrl\+Shift\+K/);
    assert.equal(byId('word-link').getAttribute('aria-keyshortcuts'), 'Control+Shift+k Meta+Shift+k');
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'k', ctrlKey: true, bubbles: true }));
    assert.equal(byId('link-dialog').open, false);
    press(fixture, editor, 'K', { ctrlKey: true, shiftKey: true });
    assert.equal(byId('link-text').value, 'lph');
    byId('link-cancel').click();
    assert.equal(document.getSelection().toString(), 'lph');
});

test('links preserve formatting and selection across runs, save, edit at the caret and remove', async t => {
    const fixture = await openWord(t);
    const { editor, byId, document, saves, status } = fixture;
    const link = 'https://example.test/a?b=1&c=2#section';
    select(fixture, textNode(fixture, editor, ' Omega'), 6, textNode(fixture, editor, 'Alpha'), 0);
    press(fixture, editor, 'k', { ctrlKey: true });
    assert.ok(byId('link-dialog').hasAttribute('data-editor-panel'));
    assert.equal(document.activeElement, byId('link-url'));
    assert.equal(byId('link-text').value, 'Alpha Omega');
    assert.equal(byId('link-open').hasAttribute('href'), false);
    byId('link-url').value = link;
    byId('link-apply').click();
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'Alpha Omega');
    assert.equal(editor.querySelector('.word-link').textContent, 'Alpha Omega');
    assert.equal(editor.querySelector('a'), null);
    assert.equal(status(), 'dirty');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[0].runs, [
        run('Alpha', 0, { ...typography, link }), run(' Omega', 1, { link }),
    ]);

    select(fixture, textNode(fixture, editor, ' Omega'), 2);
    byId('word-link').click();
    assert.equal(byId('link-text').value, 'Alpha Omega');
    assert.equal(byId('link-url').value, link);
    assert.equal(byId('link-open').href, link);
    assert.equal(byId('link-open').target, '_blank');
    assert.equal(byId('link-open').rel, 'noopener noreferrer');
    const updated = 'http://example.test/new';
    byId('link-url').value = updated;
    byId('link-apply').click();
    assert.ok(document.getSelection().isCollapsed);
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs[0].runs, [
        run('Alpha', 0, { ...typography, link: updated }), run(' Omega', 1, { link: updated }),
    ]);
    byId('word-link').click();
    byId('link-remove').click();
    assert.equal(editor.querySelector('.word-link'), null);
    await saveShortcut(fixture);
    assert.deepEqual(saves[2].body.paragraphs[0].runs, [
        run('Alpha', 0, { ...typography, link: null }), run(' Omega', 1, { link: null }),
    ]);
    byId('undo').click();
    assert.equal(editor.querySelector('.word-link').title, updated);
    byId('redo').click();
    assert.equal(status(), 'saved');
});

test('link insertion validates URLs, inserts literal text and undoes in one step', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, byId, status, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 2);
    press(fixture, editor, 'k', { metaKey: true });
    byId('link-text').value = '<img src=x>';
    for (const address of ['', 'javascript:alert(1)', '//example.test', 'https:///bad', 'https://a b', 'https://a\\b',
        'https://user:pass@example.test', 'https://@example.test', 'https://bad%zz', 'https://example.test/' + 'a'.repeat(4096)]) {
        byId('link-url').value = address;
        byId('link-apply').click();
        assert.ok(byId('link-error').textContent);
        assert.ok(byId('link-dialog').open);
        assert.equal(status(), 'saved');
    }
    const link = 'https://example.test/@path';
    byId('link-url').value = link;
    byId('link-apply').click();
    assert.equal(editor.querySelector('img, a'), null);
    assert.equal(editor.firstElementChild.textContent, 'Fi<img src=x>rst');
    assert.equal(editor.querySelector('.word-link').textContent, '<img src=x>');
    await saveShortcut(fixture);
    assert.equal(saves[0].body.paragraphs[0].runs[1].link, link);
    byId('word-link').click();
    assert.equal(byId('link-text').value, '<img src=x>');
    byId('link-text').value = 'New label';
    byId('link-apply').click();
    assert.equal(editor.querySelector('.word-link').textContent, 'New label');
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(editor.querySelector('.word-link').textContent, '<img src=x>');
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(editor.firstElementChild.textContent, 'First');
    assert.equal(editor.querySelector('.word-link'), null);
});

test('superscript and subscript exclude one another and survive reload, typing and unrelated edits with links', async t => {
    const link = 'https://example.test/doc';
    const data = { ...plain, paragraphs: [paragraph(0, [run('First', 0, { link })]), plain.paragraphs[1]] };
    const fixture = await openWord(t, { data });
    const { editor, byId, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    byId('subscript').click();
    assert.equal(editor.querySelector('sub').textContent, 'First');
    byId('superscript').click();
    assert.equal(editor.querySelector('sub'), null);
    assert.equal(byId('subscript').getAttribute('aria-pressed'), 'false');
    assert.equal(byId('superscript').getAttribute('aria-pressed'), 'true');
    byId('undo').click();
    assert.equal(editor.querySelector('sub').textContent, 'First');
    byId('redo').click();
    await saveShortcut(fixture);
    const linked = { link, verticalAlign: 'superscript' };
    assert.deepEqual(saves[0].body.paragraphs[0].runs, [run('First', 0, linked)]);
    const reloaded = await openWord(t, { data: { ...plain, paragraphs: saves[0].body.paragraphs } });
    assert.equal(reloaded.editor.querySelector('.word-link sup').textContent, 'First');
    await typeText(reloaded, textNode(reloaded, reloaded.editor, 'Second'), 3, '!');
    await saveShortcut(reloaded);
    assert.deepEqual(reloaded.saves[0].body.paragraphs[0].runs, [run('First', 0, linked)]);
    await typeText(reloaded, textNode(reloaded, reloaded.editor, 'First'), 2, '!');
    await saveShortcut(reloaded);
    assert.deepEqual(reloaded.saves[1].body.paragraphs[0].runs, [run('Fi!rst', 0, linked)]);
    reloaded.byId('clear-format').click();
    assert.equal(reloaded.editor.querySelector('sup'), null);
    await saveShortcut(reloaded);
    assert.deepEqual(reloaded.saves[2].body.paragraphs[0].runs, [run('Fi!rst', 0, { link, verticalAlign: null })]);
});

test('link panel defers peer refresh, restores the selection on Escape and reloads the peer link', async t => {
    const link = 'https://example.test/peer';
    const fresh = { ...collaborative, version: 'peer-link',
        paragraphs: [paragraph(0, [run('First', 0, { link })]), plain.paragraphs[1]] };
    const fixture = await openWord(t, { data: collaborative, fresh });
    const { editor, byId, document, reads, status } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 1, first, 3);
    byId('word-link').click();
    await fixture.advance(5000, fresh.version);
    assert.equal(reads.length, 1);
    press(fixture, byId('link-url'), 'Escape');
    assert.equal(byId('link-dialog').open, false);
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'ir');
    await fixture.advance(5000, fresh.version);
    assert.equal(reads.length, 2);
    assert.equal(status(), 'saved');
    assert.equal(editor.querySelector('.word-link').title, link);
});

test('Format painter copies caret marks once, preserving target links, run origins, selection and list layout', async t => {
    const format = { ...typography, bold: true, strike: true, highlight: 'yellow', verticalAlign: 'superscript' };
    const link = 'https://example.test/target';
    const source = paragraph(0, [run('First', 0, { ...format, link: 'https://example.test/source' })]);
    const target = { ...paragraph(1, [
        run('Sec', 0, { italic: true }), run('ond', 1, { link, underline: true, verticalAlign: 'subscript' }),
    ]), list: 'ordered', align: 'right', lineSpacing: 1.5 };
    const fixture = await openWord(t, { data: { ...plain, paragraphs: [source, target] } });
    const { editor, byId, document, saves, status, window } = fixture;
    const painter = byId('format-painter');
    const release = () => editor.dispatchEvent(new window.PointerEvent('pointerup', { bubbles: true, button: 0 }));
    select(fixture, textNode(fixture, editor, 'First'), 2);
    painter.click();
    assert.equal(painter.getAttribute('aria-pressed'), 'true');
    assert.match(byId('format-painter-hint').textContent, /Enter.*Esc/);
    const start = textNode(fixture, editor, 'Sec');
    const end = textNode(fixture, editor, 'ond');
    select(fixture, start, 1);
    release();
    select(fixture, end, 2, start, 1);
    assert.equal(status(), 'saved');
    release();
    assert.equal(painter.getAttribute('aria-pressed'), 'false');
    assert.equal(byId('format-painter-hint').textContent, '');
    const selection = document.getSelection();
    assert.equal(selection.toString(), 'econ');
    assert.equal(selection.anchorNode, selection.getRangeAt(0).endContainer);
    assert.equal(selection.focusNode, selection.getRangeAt(0).startContainer);
    assert.equal(status(), 'dirty');
    byId('undo').click();
    assert.equal(status(), 'saved');
    byId('redo').click();
    select(fixture, textNode(fixture, editor, 'S'), 0, textNode(fixture, editor, 'S'), 1);
    release();
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [source, { ...target, runs: [
        run('S', 0, { italic: true }), run('ec', 0, format), run('on', 1, { ...format, link }),
        run('d', 1, { link, underline: true, verticalAlign: 'subscript' }),
    ] }]);
    const reloaded = await openWord(t, { data: { ...plain, paragraphs: saves[0].body.paragraphs } });
    const paintedLink = reloaded.editor.lastElementChild.querySelector('.word-link');
    assert.equal(paintedLink.title, link);
    assert.equal(paintedLink.querySelector('strong s sup').textContent, 'on');
});

test('Format painter samples the first selected character, clears absent marks and accepts Enter or Escape', async t => {
    const source = paragraph(0, [run('Fi', 0), run('rst', 1, { bold: true })]);
    const target = { ...paragraph(1, [run('Second', 0, { ...typography, highlight: 'red', italic: true })]), style: 'quote' };
    const fixture = await openWord(t, { data: { ...plain, paragraphs: [source, target] } });
    const { editor, document, byId, saves, status } = fixture;
    const painter = byId('format-painter');
    const second = textNode(fixture, editor, 'Second');
    for (const key of ['Escape', 'Enter']) {
        select(fixture, textNode(fixture, editor, 'rst'), 3, textNode(fixture, editor, 'Fi'), 1);
        painter.focus();
        painter.click();
        assert.equal(document.activeElement, editor);
        assert.equal(document.getSelection().toString(), 'irst');
        select(fixture, second, 0, second, 6);
        assert.equal(status(), 'saved');
        press(fixture, editor, key);
        assert.equal(painter.getAttribute('aria-pressed'), 'false');
        assert.equal(document.getSelection().toString(), 'Second');
    }
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [source, { ...target, runs: [run('Second', 0, { highlight: 'none' })] }]);
});

test('Format painter disarms across protected content, review drafts and mode changes', async t => {
    const fixture = await openWord(t);
    const { editor, byId, status } = fixture;
    const painter = byId('format-painter');
    const alpha = textNode(fixture, editor, 'Alpha');
    const next = textNode(fixture, editor, 'Next paragraph');
    select(fixture, alpha, 2);
    painter.click();
    select(fixture, alpha, 2, next, 3);
    assert.equal(painter.disabled, true);
    assert.equal(painter.getAttribute('aria-pressed'), 'false');
    select(fixture, next, 0, next, 4);
    painter.click();
    byId('add-comment').click();
    assert.equal(painter.disabled, true);
    assert.equal(painter.getAttribute('aria-pressed'), 'false');
    byId('review-cancel').click();
    assert.equal(painter.disabled, false);
    painter.click();
    change(fixture, byId('review-mode'), 'suggesting');
    assert.equal(painter.disabled, true);
    assert.equal(painter.getAttribute('aria-pressed'), 'false');
    assert.equal(status(), 'saved');
    const readOnly = await openWord(t, { data: { ...imported, canEdit: false } });
    assert.equal(readOnly.byId('format-painter').disabled, true);
});

test('the toolbar shows Normal defaults without adding direct formatting', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, byId, document, saves, status } = fixture;
    const font = byId('font-family');
    const size = byId('font-size');
    assert.equal(document.querySelector('.library-link').getAttribute('href'), '/custom/library');
    assert.equal(byId('style-normal').getAttribute('aria-pressed'), 'true');
    assert.equal(font.dataset.source, 'inherited');
    assert.equal(size.dataset.source, 'inherited');
    assert.equal(font.selectedOptions[0].textContent, 'Aptos');
    assert.equal(size.selectedOptions[0].textContent, '12 pt');
    assert.equal(status(), 'saved');

    const node = textNode(fixture, editor.firstElementChild, 'First');
    select(fixture, node, 0, node, 5);
    font.focus();
    assert.equal(document.activeElement, font);
    change(fixture, font, 'Aptos');
    size.focus();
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

const documentStyles = [
    { id: 'Normal', name: 'Normal', align: 'left', canApply: true, editable: true,
        paragraph: { font: 'Carlito', size: 11, color: '#213740', after: 5.25 } },
    { id: 'Lead', name: 'Section introduction', align: 'left', canApply: true, editable: true,
        paragraph: { font: 'Carlito', size: 12, color: '#4C646C', keepNext: true, keepLines: true } },
    { id: 'Note', name: 'Project note', align: 'left', canApply: true, editable: true,
        paragraph: { font: 'Carlito', size: 10.5, color: '#16313C', fill: '#DFEFE9', before: 5, after: 5,
            lineHeight: 260 / 240, leftBorder: { width: 2.5, color: '#12665E', space: 8 } } },
    { id: 'Locked', name: 'Locked', canApply: false, editable: false },
    { id: 'Header', name: 'Header', align: 'left', canApply: false, editable: true,
        paragraph: { bold: true, size: 8.5, bottom: { width: 1, color: '#CCDAD6', space: 6 } } },
];

function styledDocument(ids = ['Note', 'Normal'], styles = documentStyles) {
    return { ...plain, layout: { styles, blocks: ids.map(styleId => ({
        paragraph: { ...styles.find(style => style.id === styleId).paragraph, styleId, canApplyStyle: true },
    })) } };
}

test('native style gallery applies exact document IDs to a mixed selection and restores it through undo', async t => {
    const fixture = await openWord(t, { data: styledDocument(), history: true,
        styleResponse: () => styledDocument(['Lead', 'Lead']) });
    const { editor, document, byId, saves } = fixture;
    const gallery = byId('word-style-gallery');
    const trigger = byId('word-style-expand');
    const selected = () => gallery.querySelector('[aria-pressed=true]')?.dataset.style;
    assert.equal(selected(), 'Note');
    assert.equal(trigger.getAttribute('aria-description'), 'Current style: Project note');
    assert.equal(gallery.querySelectorAll('[data-style]').length, documentStyles.length);
    assert.equal(gallery.querySelector('[data-style="Note"] span').style.borderLeftWidth, '2.5pt');
    assert.equal(gallery.querySelector('[data-style="Header"]').disabled, true);
    assert.equal(gallery.querySelector('[data-edit-style="Header"]').disabled, false);
    assert.equal(gallery.querySelector('[data-edit-style="Locked"]').disabled, true);
    select(fixture, textNode(fixture, editor.firstElementChild, 'First'), 2,
        textNode(fixture, editor.lastElementChild, 'Second'), 3);
    assert.equal(selected(), undefined);
    assert.equal(byId('word-style-edit').disabled, true);
    trigger.click();
    assert.equal(document.activeElement, byId('style-normal'));
    press(fixture, document.activeElement, 'End');
    assert.equal(document.activeElement.dataset.editStyle, 'Header');
    press(fixture, document.activeElement, 'Home');
    press(fixture, gallery.querySelector('[data-style="Normal"]'), 'ArrowRight');
    assert.equal(document.activeElement.dataset.style, 'Lead');
    document.activeElement.click();
    await setImmediate();
    assert.deepEqual(saves[0].body, { version: 'revision-1', styleEdit: { kind: 'applyStyle', id: 'Lead', sources: [0, 1] } });
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assert.equal(selected(), 'Lead');
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSec');
    assert.equal(editor.firstElementChild.style.fontSize, '12pt');
    assert.equal(editor.firstElementChild.style.breakInside, 'avoid');
    assert.equal(editor.firstElementChild.style.breakAfter, 'avoid');
    byId('undo').click();
    await setImmediate();
    assert.equal(saves[1].body.restore, 'proof-2');
    assert.equal(selected(), undefined);
    assert.equal(editor.firstElementChild.style.borderLeftWidth, '2.5pt');
    byId('redo').click();
    await setImmediate();
    assert.equal(selected(), 'Lead');
});

test('a custom style can enter and leave the document outline without changing its text or appearance', async t => {
    const styles = structuredClone(documentStyles);
    styles[2].canEditOutlineLevel = true;
    const fixture = await openWord(t, { data: styledDocument(undefined, styles), history: true,
        styleResponse: edit => {
            const updated = structuredClone(styles);
            updated[2].paragraph.outlineLevel = edit.properties.outlineLevel || null;
            return styledDocument(undefined, updated);
        } });
    const { editor, byId, document, saves } = fixture;
    const text = editor.firstElementChild.textContent;
    const level = document.querySelector('#word-style-fields [name="outlineLevel"]');
    const heading = () => byId('outline').querySelector('[data-level="4"] button');
    for (const [before, after] of [['0', '4'], ['4', '0']]) {
        byId('word-style-edit').click();
        assert.equal(level.parentElement.hidden, false);
        assert.equal(level.value, before);
        level.value = after;
        level.dispatchEvent(new fixture.window.Event('input', { bubbles: true }));
        byId('object-apply').click();
        await setImmediate();
        assert.deepEqual(saves.at(-1).body.styleEdit, { kind: 'updateStyle', id: 'Note',
            properties: { outlineLevel: Number(after) } });
        assert.equal(heading()?.textContent, after === '4' ? text : undefined);
        assert.equal(editor.firstElementChild.textContent, text);
        assert.equal(editor.firstElementChild.style.fontSize, '10.5pt');
    }
});

test('native style definition uses a nonmodal draft, sparse properties and refreshed previews', async t => {
    const styles = structuredClone(documentStyles);
    Object.assign(styles[2].paragraph, { size: 13.5, italic: true, keepLines: true, after: 6.25,
        leftBorder: { width: 2.5, color: '#334455', space: 8 } });
    const fixture = await openWord(t, { data: styledDocument(), history: true,
        styleResponse: () => styledDocument(['Note', 'Normal'], styles) });
    const { window, byId, document, saves, editor, status } = fixture;
    const edit = byId('word-style-edit');
    const dialog = byId('object-dialog');
    const fields = byId('word-style-fields');
    const field = name => fields.querySelector('[name="' + name + '"]');
    edit.click();
    assert.ok(dialog.open && dialog.hasAttribute('data-editor-panel'));
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assert.equal(document.activeElement, field('font'));
    assert.ok(field('outlineLevel').disabled && field('outlineLevel').parentElement.hidden);
    assert.equal(field('size').value, '10.5');
    assert.equal(field('leftSpace').value, '8');
    assert.equal(field('fill').value, '#dfefe9');
    assert.equal(byId('object-apply').disabled, true);
    field('size').value = '13.5';
    field('italic').click();
    field('keepLines').click();
    field('after').value = '6.25';
    field('leftColor').value = '#334455';
    field('leftColor').dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.equal(status(), 'dirty');
    assert.equal(byId('word-style-preview').style.fontStyle, 'italic');
    assert.equal(editor.firstElementChild.style.fontSize, '10.5pt');
    press(fixture, field('font'), 'Escape');
    assert.ok(dialog.open);
    assert.equal(document.activeElement, byId('object-cancel'));
    byId('object-apply').click();
    await setImmediate();
    assert.deepEqual(saves[0].body, { version: 'revision-1', styleEdit: { kind: 'updateStyle', id: 'Note',
        properties: { size: 13.5, italic: true, keepLines: true, afterTwips: 125,
            leftBorder: { width: 2.5, color: '#334455', space: 8 } } } });
    assert.equal(dialog.open, false);
    assert.equal(status(), 'saved');
    assert.equal(document.activeElement, editor);
    assert.equal(editor.firstElementChild.style.fontSize, '13.5pt');
    assert.equal(document.querySelector('[data-style="Note"] span').style.fontStyle, 'italic');
    byId('undo').click();
    await setImmediate();
    assert.equal(editor.firstElementChild.style.fontSize, '10.5pt');
    assert.equal(document.querySelector('[data-style="Note"] span').style.fontStyle, '');
});

test('editing a different native definition keeps the selected paragraph and flushes typing separately', async t => {
    const fixture = await openWord(t, { data: styledDocument(), history: true, styleResponse: () => ({}) });
    const { window, editor, byId, document, saves } = fixture;
    await typeText(fixture, textNode(fixture, editor.firstElementChild, 'First'), 0, 'New ');
    byId('word-style-expand').click();
    document.querySelector('[data-edit-style="Header"]').click();
    const fields = byId('word-style-fields');
    const field = name => fields.querySelector('[name="' + name + '"]');
    assert.equal(byId('object-title').textContent, 'Edit style · Header');
    assert.equal(field('bottomWidth').value, '1');
    assert.equal(field('bottomSpace').value, '6');
    field('bold').click();
    field('pageBreakBefore').click();
    field('bottomWidth').value = '0';
    field('lineRule').value = 'exact';
    field('lineRule').dispatchEvent(new window.Event('input', { bubbles: true }));
    field('line').value = '14.5';
    byId('object-apply').click();
    await setImmediate();
    assert.equal(saves.length, 2);
    assert.equal(saves[0].body.paragraphs[0].runs.map(r => r.text).join(''), 'New First');
    assert.equal(saves[1].token, 'token-2');
    assert.deepEqual(saves[1].body, { version: 'revision-2', styleEdit: { kind: 'updateStyle', id: 'Header',
        properties: { bold: false, pageBreakBefore: true, lineRule: 'exact', lineTwips: 290, bottomBorder: { width: 0 } } } });
    assert.equal(document.querySelector('#word-style-gallery [aria-pressed=true]').dataset.style, 'Note');
    assert.equal(editor.firstElementChild.textContent, 'New First');
});

test('native styles respect paragraph eligibility, write permissions and read-only mode', async t => {
    const data = styledDocument();
    data.layout.blocks[0].paragraph.canApplyStyle = false;
    const fixture = await openWord(t, { data });
    const { byId, document, saves } = fixture;
    assert.equal(byId('style-normal').disabled, true);
    assert.equal(byId('word-style-edit').disabled, false);
    change(fixture, byId('review-mode'), 'viewing');
    await setImmediate();
    assert.equal(byId('word-style-edit').disabled, true);
    assert.equal(byId('word-style-expand').disabled, true);
    assert.equal(document.querySelector('#word-style-gallery button:enabled'), null);
    assert.deepEqual(saves, []);
    const locked = await openWord(t, { data: { ...styledDocument(), canWrite: false } });
    assert.equal(locked.byId('word-style-edit').disabled, true);
    assert.equal(locked.byId('style-normal').disabled, true);
});

test('native style apply remaps a shifted paragraph after typing and submits the latest history proof', async t => {
    const data = { ...styledDocument(), history: 'previous-proof' };
    const fixture = await openWord(t, { data, history: true, styleResponse: () => ({}) });
    const { editor, document, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 5);
    press(fixture, editor, 'Enter');
    select(fixture, textNode(fixture, editor, 'Second'), 3);
    document.querySelector('[data-style="Lead"]').click();
    await setImmediate();
    assert.equal(saves[0].body.paragraphs.length, 3);
    assert.deepEqual(saves[1], { token: 'token-2', body: { version: 'revision-2', history: 'proof-2',
        styleEdit: { kind: 'applyStyle', id: 'Lead', sources: [2] } } });
});

test('native style wheel scrolls one compact preview and leaves the expanded grid to scroll vertically', async t => {
    const { window, byId } = await openWord(t, { data: styledDocument(), phone: true });
    const gallery = byId('word-style-gallery');
    const buttons = gallery.querySelectorAll('[data-style]');
    Object.defineProperties(gallery, { scrollWidth: { value: 480 }, clientWidth: { value: 96 } });
    Object.defineProperty(buttons[1], 'offsetLeft', { value: 96 });
    const wheel = () => gallery.dispatchEvent(new window.WheelEvent('wheel', { deltaY: 40, cancelable: true }));
    assert.equal(wheel(), false);
    assert.equal(gallery.scrollLeft, 96);
    byId('word-style-expand').click();
    assert.equal(wheel(), true);
    assert.equal(gallery.scrollLeft, 96);
    assert.equal(gallery.querySelector('[data-edit-style="Note"]').hidden, false);
});

test('native style palette separates apply and edit, preserving the selected text and exact ID', async t => {
    const fixture = await openWord(t, { data: styledDocument(), styleResponse: () => styledDocument(['Lead', 'Normal']) });
    const { editor, window, document, byId, saves } = fixture;
    window.eval(await readFile(new URL('editor-commands.js', assets), 'utf8'));
    const query = () => {
        document.querySelector('.editor-command-trigger').click();
        const input = document.querySelector('.editor-command-input');
        input.value = 'section introduction';
        input.dispatchEvent(new window.Event('input', { bubbles: true }));
        return [...document.querySelectorAll('#editor-command-results [role="option"]')];
    };
    select(fixture, textNode(fixture, editor, 'First'), 1, textNode(fixture, editor, 'First'), 4);
    const results = query();
    assert.equal(results.length, 2);
    results.find(item => item.textContent.startsWith('Apply')).click();
    await setImmediate();
    assert.deepEqual(saves[0].body.styleEdit, { kind: 'applyStyle', id: 'Lead', sources: [0] });
    assert.equal(document.getSelection().toString(), 'irs');
    const next = query();
    assert.equal(next.length, 2);
    next.find(item => item.textContent.startsWith('Edit')).click();
    assert.equal(byId('object-title').textContent, 'Edit style · Section introduction');
    assert.equal(saves.length, 1);
});

test('native style commands open the requested definition and preserve a rejected draft', async t => {
    const fixture = await openWord(t, { data: styledDocument(), beforeSave: () =>
        Response.json({ error: 'The style is locked.' }, { status: 422 }) });
    const { byId, document, window, saves } = fixture;
    const commands = wordCommands(fixture).items.filter(item => item.label === 'Edit Section introduction style');
    assert.equal(commands.length, 1);
    commands[0].run();
    const dialog = byId('object-dialog');
    assert.equal(byId('object-title').textContent, 'Edit style · Section introduction');
    const size = byId('word-style-size');
    size.value = '0';
    size.dispatchEvent(new window.Event('input', { bubbles: true }));
    byId('object-apply').click();
    assert.equal(document.activeElement, size);
    assert.equal(saves.length, 0);
    size.value = '14';
    size.dispatchEvent(new window.Event('input', { bubbles: true }));
    byId('object-apply').click();
    await setImmediate();
    assert.equal(saves[0].body.styleEdit.id, 'Lead');
    assert.deepEqual(saves[0].body.styleEdit.properties, { size: 14 });
    assert.equal(byId('object-error').textContent, 'The style is locked.');
    assert.equal(dialog.open, true);
    assert.equal(size.value, '14');
    byId('object-cancel').click();
    assert.equal(dialog.open, false);
    assert.equal(byId('word-style-fields').disabled, true);
});

test('native style gallery never applies to a stale caret while browsing a protected paragraph', async t => {
    const data = styledDocument();
    data.paragraphs = [data.paragraphs[0], paragraph(1, [run('Protected caption', null)], 'Protected')];
    data.layout.blocks[1].paragraph.canApplyStyle = false;
    const fixture = await openWord(t, { data });
    const { editor, byId, document, saves } = fixture;
    editor.lastElementChild.focus();
    byId('word-style-expand').click();
    assert.equal(document.activeElement.dataset.editStyle, 'Normal');
    assert.equal(byId('style-normal').getAttribute('aria-pressed'), 'true');
    assert.equal(document.querySelector('[data-style="Lead"]').disabled, true);
    press(fixture, document.activeElement, 'Escape');
    editor.focus();
    assert.equal(document.querySelector('[data-style="Lead"]').disabled, false);
    assert.equal(saves.length, 0);
});

test('style gallery keyboard navigation preserves selection and applies the focused preview', async t => {
    const fixture = await openWord(t, { data: plain, phone: true });
    const { editor, document, byId, status, saves } = fixture;
    const trigger = byId('word-style-expand');
    const gallery = byId('word-style-gallery');
    const normal = byId('style-normal');
    const toolbar = byId('tools');
    assert.equal(trigger.getAttribute('aria-controls'), gallery.id);
    const node = textNode(fixture, editor.lastElementChild, 'Second');
    select(fixture, node, 1, node, 5);
    press(fixture, editor, 'F10', { altKey: true });
    assert.ok(toolbar.contains(document.activeElement));
    trigger.focus();
    press(fixture, trigger, 'ArrowDown');
    assert.equal(trigger.getAttribute('aria-expanded'), 'true');
    assert.equal(document.activeElement, normal);
    press(fixture, normal, 'End');
    assert.equal(document.activeElement, byId('style-quote'));
    press(fixture, document.activeElement, 'Escape');
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assert.equal(document.activeElement, trigger);
    assert.equal(status(), 'saved');
    press(fixture, trigger, 'Escape');
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'econ');
    normal.focus();
    press(fixture, normal, 'ArrowRight');
    assert.equal(document.activeElement, byId('style-heading1'));
    assert.equal(gallery.querySelector('[aria-pressed=true]'), normal);
    assert.equal(document.activeElement.tabIndex, 0);
    document.activeElement.click();
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'econ');
    assert.equal(editor.lastElementChild.tagName, 'H1');
    assert.equal(gallery.querySelector('[aria-pressed=true]').id, 'style-heading1');
    assert.equal(byId('font-size').selectedOptions[0].textContent, '21 pt');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [plain.paragraphs[0], { ...plain.paragraphs[1], style: 'heading1' }]);
});

test('expansion uses the same five gallery buttons and closes when editing is disabled', async t => {
    const fixture = await openWord(t, { data: plain });
    const { byId, document, editor } = fixture;
    const gallery = byId('word-style-gallery');
    const trigger = byId('word-style-expand');
    const buttons = [...gallery.querySelectorAll('button')];
    assert.equal(gallery.hidden, false);
    assert.deepEqual(buttons.map(button => button.textContent), ['Normal', 'Heading 1', 'Heading 2', 'Heading 3', 'Quote']);
    assert.equal(gallery.querySelector('[aria-pressed="true"]'), buttons[0]);

    const node = textNode(fixture, editor.lastElementChild, 'Second');
    select(fixture, node, 1, node, 5);
    buttons[1].click();
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'econ');
    assert.equal(editor.lastElementChild.tagName, 'H1');
    assert.equal(gallery.querySelector('[aria-pressed="true"]'), buttons[1]);
    assert.equal(trigger.getAttribute('aria-description'), 'Current style: Heading 1');

    trigger.click();
    assert.equal(gallery.hasAttribute('data-expanded'), true);
    assert.equal(document.activeElement, buttons[1]);
    assert.deepEqual([...gallery.querySelectorAll('button')], buttons);
    buttons[3].click();
    assert.equal(editor.lastElementChild.tagName, 'H3');
    assert.equal(gallery.querySelector('[aria-pressed="true"]'), buttons[3]);
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assert.equal(document.activeElement, editor);
    assert.equal(trigger.getAttribute('aria-description'), 'Current style: Heading 3');

    await saveShortcut(fixture);
    trigger.click();
    change(fixture, byId('review-mode'), 'viewing');
    await setImmediate();
    assert.equal(trigger.disabled, true);
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assert.ok(buttons.every(button => button.disabled));
});

test('Alt+F10 and Escape work without the shared toolbar script', async t => {
    const fixture = await openWord(t, { data: plain, loadToolbar: false });
    const { editor, document, byId } = fixture;
    const node = textNode(fixture, editor.lastElementChild, 'Second');
    select(fixture, node, 1, node, 5);
    press(fixture, editor, 'F10', { altKey: true });
    assert.equal(document.activeElement, byId('format-painter'));
    press(fixture, document.activeElement, 'Escape');
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'econ');
});

test('pointer activation preserves the selection, respects mixed styles and closes on outside interaction', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, window, document, byId } = fixture;
    const trigger = byId('word-style-expand');
    const gallery = byId('word-style-gallery');
    trigger.click();
    document.body.dispatchEvent(new window.PointerEvent('pointerdown', { bubbles: true, pointerType: 'touch' }));
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    trigger.click();
    byId('font-family').focus();
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    for (const [style, size] of [['heading2', 17], ['heading3', 14]]) {
        trigger.click();
        byId('style-' + style).firstElementChild.click();
        assert.equal(byId('font-size').selectedOptions[0].textContent, `${size} pt`);
    }
    select(fixture, textNode(fixture, editor.firstElementChild, 'First'), 2,
        textNode(fixture, editor.lastElementChild, 'Second'), 3);
    assert.equal(trigger.getAttribute('aria-description'), 'Mixed styles');
    assert.equal(byId('font-size').dataset.source, 'mixed');
    assert.equal(byId('font-family').dataset.source, 'inherited');
    change(fixture, byId('font-size'), '');
    assert.equal(byId('font-size').selectedOptions[0].textContent, 'Mixed');
    trigger.click();
    assert.equal(gallery.querySelector('[aria-pressed=true]'), null);
    byId('style-quote').click();
    assert.equal(editor.querySelectorAll('blockquote').length, 2);
    assert.equal(byId('font-size').selectedOptions[0].textContent, '12 pt');
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSec');
});

test('style samples use the same typography as the document', async t => {
    const { editor, byId, document, window } = await openWord(t, { data: plain });
    const sheet = document.createElement('style');
    sheet.textContent = await readFile(new URL('word.css', assets), 'utf8');
    document.head.append(sheet);
    for (const style of ['normal', 'heading1', 'heading2', 'heading3', 'quote']) {
        byId('word-style-expand').click();
        const sample = byId('style-' + style).firstElementChild;
        const preview = window.getComputedStyle(sample);
        sample.click();
        const applied = window.getComputedStyle(editor.firstElementChild);
        for (const property of ['fontFamily', 'fontSize', 'fontStyle', 'fontWeight', 'color', 'borderLeftWidth']) {
            assert.equal(preview[property], applied[property], `${style} ${property}`);
        }
    }
});

test('font controls and color stripe reflect the imported paragraph style and direct overrides', async t => {
    const fixture = await openWord(t, { data: {
        ...plain,
        layout: { blocks: [{ paragraph: { font: 'Carlito', size: 10.5, color: '#334455' } }, {}] },
    } });
    const { editor, byId } = fixture;
    const font = byId('font-family');
    const size = byId('font-size');
    const color = byId('text-color');
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    assert.equal(font.selectedOptions[0].textContent, 'Carlito');
    assert.equal(size.selectedOptions[0].textContent, '10.5 pt');
    assert.equal(color.value, '#334455');
    change(fixture, font, 'Aptos');
    assert.equal(font.dataset.source, 'explicit');
    change(fixture, font, '');
    assert.equal(font.selectedOptions[0].textContent, 'Carlito');
    select(fixture, textNode(fixture, editor, 'First'), 1, textNode(fixture, editor, 'Second'), 3);
    assert.equal(font.dataset.source, 'mixed');
    assert.equal(size.dataset.source, 'mixed');
    assert.equal(color.parentElement.hasAttribute('data-mixed'), true);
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
        'Yellow', 'Green', 'Cyan', 'Magenta', 'Red', 'Blue', 'Dark yellow', 'Light gray', 'Black', 'No color',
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

test('No color removes a black highlight and stays distinguishable through save and undo', async t => {
    const original = paragraph(0, [run('First', 0, { highlight: 'black' })]);
    const fixture = await openWord(t, { data: { ...plain, paragraphs: [original] } });
    const { editor, byId, document, saves } = fixture;
    const text = textNode(fixture, editor, 'First');
    const trigger = byId('text-highlight');
    select(fixture, text, 0, text, 5);
    assert.equal(trigger.dataset.value, 'black');
    assert.equal(byId('highlight-black').getAttribute('aria-selected'), 'true');
    assert.equal(editor.querySelector('[style*="background-color"]').style.backgroundColor, 'rgb(0, 0, 0)');

    trigger.click();
    byId('highlight-none').click();
    assert.equal(trigger.dataset.value, 'none');
    assert.equal(trigger.style.getPropertyValue('--highlight-color'), '');
    assert.equal(byId('highlight-none').getAttribute('aria-selected'), 'true');
    assert.equal(byId('highlight-black').getAttribute('aria-selected'), 'false');
    assert.equal(editor.querySelector('[style*="background-color"]'), null);
    assert.equal(document.getSelection().toString(), 'First');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [paragraph(0, [run('First', 0, { highlight: 'none' })])]);
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(byId('highlight-black').getAttribute('aria-selected'), 'true');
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

test('the eraser applies Normal to complete paragraphs and clears only selected text at the edges', async t => {
    const paragraphs = [
        { ...paragraph(0, [run('First', 0, { bold: true })]), style: 'heading1' },
        { ...paragraph(1, [run('Second', 0, { italic: true })]), style: 'heading2', align: 'center', lineSpacing: 1.5 },
        { ...paragraph(2, [run('Third', 0, { highlight: 'yellow' })]), style: 'quote' },
    ];
    const fixture = await openWord(t, { data: { ...plain, paragraphs } });
    const { byId, editor, document, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'Third'), 2, textNode(fixture, editor, 'First'), 2);
    byId('clear-format').click();
    assert.deepEqual([...editor.children].map(block => block.tagName), ['H1', 'P', 'BLOCKQUOTE']);
    assert.equal(editor.firstElementChild.querySelector('strong').textContent, 'Fi');
    assert.equal(editor.lastElementChild.querySelector('[style*="background-color"]').textContent, 'ird');
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSecondTh');
    assert.equal(document.getSelection().anchorNode.textContent, 'Th');
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.deepEqual([...editor.children].map(block => block.tagName), ['H1', 'H2', 'BLOCKQUOTE']);
    assert.equal(editor.querySelector('em').textContent, 'Second');
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        { ...paragraphs[0], runs: [run('Fi', 0, { bold: true }), run('rst', 0)] },
        { ...paragraphs[1], style: 'normal', runs: [run('Second', 0)] },
        { ...paragraphs[2], runs: [run('Th', 0, { highlight: 'none' }), run('ird', 0, { highlight: 'yellow' })] },
    ]);
});

test('Ctrl+Space keeps the heading style while the eraser at a caret resets the paragraph', async t => {
    const heading = { ...paragraph(0, [run('First', 0, { bold: true })]), style: 'heading1' };
    const fixture = await openWord(t, { data: {
        ...plain,
        paragraphs: [heading, plain.paragraphs[1]],
        layout: { blocks: [{ paragraph: { size: 28, bold: true, left: 18 } }, {}] },
    } });
    const { byId, editor, document, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    press(fixture, editor, ' ', { ctrlKey: true });
    assert.equal(editor.firstElementChild.tagName, 'H1');
    assert.equal(editor.firstElementChild.style.fontSize, '28pt');
    assert.equal(editor.querySelector('strong'), null);
    press(fixture, editor, 'z', { ctrlKey: true });
    select(fixture, textNode(fixture, editor, 'First'), 2);
    byId('clear-format').click();
    assert.equal(editor.firstElementChild.tagName, 'P');
    assert.equal(editor.firstElementChild.style.fontSize, '');
    assert.equal(editor.firstElementChild.style.marginLeft, '18pt');
    assert.equal(editor.querySelector('strong'), null);
    assert.equal(document.getSelection().anchorOffset, 2);
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [plain.paragraphs[0], plain.paragraphs[1]]);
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
    assert.equal(byId('spacing-value').closest('[hidden]'), null);
    press(fixture, trigger, 'End');
    press(fixture, trigger, 'Escape');
    assert.equal(status(), 'saved');
    press(fixture, trigger, 'Home');
    press(fixture, trigger, 'ArrowDown');
    press(fixture, trigger, 'Enter');
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSec');
    assert.equal(byId('spacing-value').textContent, '1.15');
    assert.equal(byId('spacing-options').querySelector('[aria-selected="true"]').id, 'spacing-1-15');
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

test('the line spacing menu reports inherited values and can restore them after a direct override', async t => {
    const data = {
        ...plain,
        layout: { blocks: [{ paragraph: { lineHeight: 1.15 } }, { paragraph: { exactLineHeight: 17 } }] }
    };
    const fixture = await openWord(t, { data });
    const { editor, byId, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    const second = textNode(fixture, editor, 'Second');
    select(fixture, first, 1);
    assert.equal(byId('spacing-value').textContent, '1.15 from style');
    select(fixture, second, 1);
    assert.equal(byId('spacing-value').textContent, 'Exactly 17 pt from style');
    select(fixture, first, 1, second, 2);
    assert.equal(byId('spacing-value').textContent, 'Mixed');
    byId('line-spacing').click();
    byId('spacing-double').click();
    await saveShortcut(fixture);
    assert.equal(byId('spacing-value').textContent, '2');
    byId('line-spacing').click();
    byId('spacing-style').click();
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs.map(p => p.lineRule), ['inherit', 'inherit']);
    assert.equal(byId('spacing-value').textContent, 'Mixed');
});

test('page break actions split styled text at the caret and survive save, undo and redo', async t => {
    const first = { ...plain.paragraphs[0], settings: { afterTwips: 160 }, lineRule: 'exact', lineTwips: 370,
        runs: [run('First', 0, { bold: true, highlight: 'yellow' })] };
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [first, plain.paragraphs[1]],
        layout: { blocks: [{ paragraph: { font: 'Georgia', inherited: { left: 12 } } }, {}] },
    } });
    const { editor, byId, saves, document } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 2);
    press(fixture, editor, 'Enter', { metaKey: true });
    const blocks = () => [...editor.querySelectorAll(':scope > p')];
    assert.deepEqual(blocks().map(block => block.textContent), ['Fi', 'rst', 'Second']);
    assert.equal(blocks()[1].style.marginLeft, '12pt');
    assert.match(blocks()[1].style.fontFamily, /Georgia/);
    assert.equal(blocks()[1].querySelector('strong').textContent, 'rst');
    assert.equal(blocks()[1].hasAttribute('data-page-start'), true);
    assert.equal(document.getSelection().anchorOffset, 0);
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[1], {
        ...paragraph(null, [run('rst', null, { bold: true, highlight: 'yellow' })]),
        splitFrom: 0, lineRule: 'exact', lineTwips: 370, settings: { afterTwips: 160, pageBreakBefore: true },
    });

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.deepEqual(blocks().map(block => block.textContent), ['First', 'Second']);
    await saveShortcut(fixture);
    assert.equal(saves[1].body.paragraphs.length, 2);
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    assert.equal(blocks()[1].hasAttribute('data-page-start'), true);
    await saveShortcut(fixture);
    assert.equal(saves[2].body.paragraphs[1].splitFrom, 0);

    select(fixture, textNode(fixture, editor, 'rst'), 1);
    byId('line-spacing').click();
    byId('paragraph-settings').click();
    assert.equal(byId('paragraph-page-break').value, 'true');
    change(fixture, byId('paragraph-page-break'), 'style');
    byId('paragraph-apply').click();
    assert.equal(blocks()[1].hasAttribute('data-page-start'), false);
    await saveShortcut(fixture);
    assert.deepEqual(saves[3].body.paragraphs[1].settings, { afterTwips: 160 });

    select(fixture, textNode(fixture, editor, 'Second'), 0);
    byId('insert-page-break').click();
    assert.deepEqual(blocks().map(block => block.textContent), ['Fi', 'rst', '', 'Second']);
    assert.equal(blocks()[3].hasAttribute('data-page-start'), true);
});

test('paragraph settings edit only chosen fields in a mixed selection and restore style values', async t => {
    const inherited = { before: 6, after: 3, left: 12, right: 4, breakBefore: true };
    const first = {
        ...plain.paragraphs[0], lineSpacing: 1.75, settings: { beforeTwips: 200, leftTwips: -60, pageBreakBefore: false },
    };
    const second = { ...plain.paragraphs[1], lineRule: 'exact', lineTwips: 420, settings: { leftTwips: 240 } };
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [first, second], layout: { blocks: [
            { paragraph: { ...inherited, before: 10, left: -3, breakBefore: false, minimumLineHeight: 16, inherited } },
            { paragraph: { left: 12, exactLineHeight: 18, inherited: { left: 8 } } },
        ] },
    } });
    const { editor, byId, saves, document } = fixture;
    select(fixture, textNode(fixture, editor, 'Second'), 3, textNode(fixture, editor, 'First'), 1);
    byId('line-spacing').click();
    press(fixture, byId('line-spacing'), 'Tab');
    assert.equal(document.activeElement, byId('paragraph-settings'));
    byId('paragraph-settings').click();
    assert.equal(byId('paragraph-before').placeholder, 'Mixed');
    assert.equal(byId('paragraph-left').placeholder, 'Mixed');
    assert.equal(byId('paragraph-line-rule').value, 'mixed');
    change(fixture, byId('paragraph-right'), '8.5');
    change(fixture, byId('paragraph-line-rule'), 'atLeast');
    change(fixture, byId('paragraph-line-value'), '26.25');
    byId('paragraph-apply').click();
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'irstSec');
    assert.equal(editor.firstElementChild.style.marginRight, '8.5pt', editor.firstElementChild.outerHTML);
    assert.ok(editor.firstElementChild.hasAttribute('data-minimum-spacing'));
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs.map(p => p.settings), [
        { ...first.settings, rightTwips: 170 }, { ...second.settings, rightTwips: 170 },
    ]);
    assert.deepEqual(saves[0].body.paragraphs.map(p => [p.lineRule, p.lineTwips]), [['atLeast', 525], ['atLeast', 525]]);

    byId('line-spacing').click();
    byId('paragraph-settings').click();
    byId('paragraph-reset').click();
    byId('paragraph-apply').click();
    assert.equal(editor.firstElementChild.style.marginTop, '6pt');
    assert.equal(editor.firstElementChild.style.marginLeft, '12pt');
    assert.equal(editor.firstElementChild.style.marginRight, '4pt');
    assert.equal(editor.firstElementChild.style.getPropertyValue('--word-minimum-line-height'), '16pt');
    assert.equal(editor.firstElementChild.hasAttribute('data-page-start'), true);
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs.map(p => [p.lineRule, p.settings]), [['inherit', {}], ['inherit', {}]]);

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(editor.firstElementChild.style.marginRight, '8.5pt');
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    assert.equal(editor.firstElementChild.style.marginRight, '4pt');
});

test('indent buttons use each paragraph width and layout controls respect protected content and modes', async t => {
    const fixture = await openWord(t, { data: {
        ...reviewable, paragraphs: [...plain.paragraphs, { ...imported.paragraphs[1], source: 2 }, paragraph(3, [run('Third', 0)])],
        layout: { blocks: [{ paragraph: { left: 12 } }, { paragraph: { left: 6 } }, {}, {}] },
    } });
    const { editor, byId, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 1, textNode(fixture, editor, 'Second'), 3);
    byId('increase-indent').click();
    assert.deepEqual([...editor.querySelectorAll(':scope > p')].slice(0, 2).map(p => p.style.marginLeft), ['30pt', '24pt']);
    byId('decrease-indent').click();
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs.slice(0, 2).map(p => p.settings), [{ leftTwips: 240 }, { leftTwips: 120 }]);

    select(fixture, textNode(fixture, editor, 'First'), 2, textNode(fixture, editor, 'Third'), 3);
    for (const id of ['line-spacing', 'insert-page-break', 'increase-indent', 'decrease-indent', 'word-link', 'superscript', 'subscript']) {
        assert.equal(byId(id).disabled, true, id);
    }
    select(fixture, textNode(fixture, editor, 'First'), 2);
    for (const mode of ['viewing', 'suggesting']) {
        change(fixture, byId('review-mode'), mode);
        assert.equal(byId('insert-page-break').disabled, true);
        assert.equal(byId('increase-indent').disabled, true);
        for (const id of ['word-link', 'superscript', 'subscript']) assert.equal(byId(id).disabled, true);
        editor.dispatchEvent(new fixture.window.KeyboardEvent('keydown', { key: 'k', ctrlKey: true, bubbles: true }));
        assert.equal(byId('link-dialog').open, false);
    }
    press(fixture, editor, 'Enter', { ctrlKey: true });
    assert.equal(editor.querySelector('[data-page-start]'), null);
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
        [first, '1.35 in browser', '1.35 in browser'],
        [second, '1.75', 'Imported line spacing, 1.75 lines'],
        [exact, 'Exactly 24.25 pt', 'Imported line spacing, exactly 24.25 pt'],
        [minimum, 'At least 24.25 pt', 'Imported line spacing, at least 24.25 pt'],
    ]) {
        select(fixture, node, 1);
        assert.equal(spacingValue.textContent, label);
        assert.equal(trigger.hasAttribute('data-inherited'), node === first);
        assert.equal(trigger.getAttribute('aria-description'), description);
        assert.equal(trigger.title, node === first ? 'Line spacing: ' + description : description);
        trigger.click();
        assert.equal(spacingValue.closest('[hidden]'), null);
        assert.equal(byId('spacing-options').querySelector('[aria-selected="true"]'), node === first ? byId('spacing-style') : null);
        press(fixture, trigger, 'Escape');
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

test('Word autosaves the composed text after composition ends', async t => {
    const fixture = await openWord(t, { data: collaborative });
    const { editor, window, byId, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 5);
    editor.dispatchEvent(new window.CompositionEvent('compositionstart', { bubbles: true }));
    await typeText(fixture, first, 5, '語', { isComposing: true });
    hidePage(fixture);
    await fixture.advance(1500);
    assert.equal(saves.length, 0);
    editor.dispatchEvent(new window.CompositionEvent('compositionend', { bubbles: true, data: '語' }));
    await fixture.advance(1500);
    assert.equal(saves.length, 1);
    assert.equal(saves[0].body.paragraphs[0].runs[0].text, 'First語');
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
    assert.equal(byId('protected-note'), null);
    assert.ok(protectedBlock.title);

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

test('phone header keeps the same controls and document and navigation stays in the workspace', async t => {
    const data = {
        ...imported,
        paragraphs: [{ ...paragraph(0, [run('Heading', 0)]), style: 'heading1' }, ...imported.paragraphs.slice(1)],
    };
    const fixture = await openWord(t, { data });
    const { editor, byId, document, resizeEditor } = fixture;
    const outline = byId('outline');
    const headingButton = byId('outline-items').querySelector('button');
    const mode = byId('review-mode');
    const modeRow = mode.parentElement;
    const comment = byId('add-comment');
    const review = byId('review-toggle');

    mode.focus();
    resizeEditor(390);
    assert.equal(document.activeElement, mode);
    assert.equal(outline.parentElement, byId('workspace'));
    assert.equal(outline.hidden, true);
    assert.equal(mode.parentElement, modeRow);
    assert.ok(modeRow.contains(comment));
    assert.ok(modeRow.contains(review));
    for (const value of ['suggesting', 'viewing']) {
        change(fixture, mode, value);
        await setImmediate();
        assert.equal(document.body.dataset.mode, value);
        assert.equal(byId('style-normal').closest('[hidden]'), null);
        assert.equal(byId('style-normal').disabled, true);
        assert.equal(byId('word-insert-table').disabled, true);
        assert.equal(byId('zoom').closest('[hidden]'), null);
        assert.equal(byId('print').closest('[hidden]'), byId('editor-file-menu'));
        assert.equal(comment.disabled, value === 'viewing');
    }
    change(fixture, mode, 'editing');
    assert.equal(byId('style-normal').disabled, false);
    assert.equal(byId('word-insert-table').disabled, false);

    byId('editor-tab-view').click();
    byId('word-outline').click();
    assert.equal(outline.hidden, false);
    headingButton.focus();
    press(fixture, headingButton, 'Escape');
    assert.equal(document.activeElement, editor);
    assert.equal(outline.hidden, true);
    byId('editor-tab-view').click();
    byId('word-outline').click();
    assert.equal(outline.hidden, false);
    const heading = editor.querySelector('h1');
    let scrolled = false;
    heading.scrollIntoView = () => { scrolled = true; };
    headingButton.click();
    assert.equal(outline.hidden, true);
    assert.equal(scrolled, true);
    assert.equal(document.getSelection().anchorNode.parentElement.closest('h1'), heading);

    resizeEditor(1440);
    assert.equal(outline.parentElement, byId('workspace'));
    assert.equal(outline.hidden, false);
    assert.equal(byId('outline-items').querySelector('button'), headingButton);
    assert.equal(document.activeElement, editor);
    assert.equal(document.querySelector('.masthead #review-mode'), mode);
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
            t.after(() => this.thread.terminate());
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
        assert.equal(editor.querySelector('.find-match'), null);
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

function updateTableText({ source, text }, current) {
    const layout = structuredClone(current.layout);
    layout.blocks[source].table.rows[0].cells[0].paragraphs[0].runs = [run(text, null)];
    const paragraphs = current.paragraphs.map(item => item.source === source
        ? { ...item, runs: [run(text + '\nProtected cell\n', null)] } : item);
    return { layout, paragraphs };
}

async function saveTableText(fixture, text) {
    fixture.editor.querySelector('[data-object-edit="text"]').click();
    objectField(fixture, 'word-cell-text', text);
    press(fixture, fixture.byId('word-cell-text'), 'Enter');
    await setImmediate();
    assert.equal(fixture.byId('word-cell-edit').hidden, true, fixture.byId('word-cell-error').textContent);
}

test('rapid Word Undo and Redo keep unchanged review cards and their actions current', async t => {
    const note = comment('1', 3, 'Check this', 0, 7);
    const fixture = await openWord(t, {
        data: {
            ...objectDocument,
            paragraphs: [...objectDocument.paragraphs, paragraph(3, [run('Comment anchor', 0)], 'Reviewed.')],
            layout: { blocks: [...objectDocument.layout.blocks, {}] },
            comments: [note],
        },
        history: true,
        objectResponse: updateTableText,
        reviewResponse: () => ({ comments: [{ ...note, resolved: true, canReview: false }] }),
    });
    const { editor, document, byId, saves } = fixture;
    const card = reviewItem(fixture, 'comment', note.id);
    const jump = card.querySelector('.review-jump');
    const resolve = card.querySelector('[data-review-action="resolve"]');
    await saveTableText(fixture, 'New cell');
    assert.equal(reviewItem(fixture, 'comment', note.id), card);

    card.focus();
    byId('undo').click();
    assert.equal(jump.disabled, true);
    assert.equal(resolve.disabled, true);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(saves.slice(1).map(({ body }) => body.restore), ['proof-2', 'proof-3']);
    assert.equal(editor.querySelector('[data-object-edit="text"]').textContent, 'New cell');
    assert.equal(reviewItem(fixture, 'comment', note.id), card);
    assert.equal(document.activeElement, card);

    jump.click();
    assert.equal(card.getAttribute('aria-current'), 'true');
    assert.equal(byId('review-position').textContent, '1 of 1');
    assert.equal(document.activeElement, editor.lastElementChild);
    resolve.click();
    await setImmediate();
    assert.equal(saves[3].token, 'token-4');
    assert.equal(saves[3].body.version, 'revision-4');
    assert.deepEqual(saves[3].body.review, { kind: 'resolve', id: note.id, source: note.source });
    const resolved = reviewItem(fixture, 'comment', note.id);
    assert.notEqual(resolved, card);
    assert.equal(resolved.querySelector('.review-jump').textContent, 'Resolved comment');
    assert.equal(resolved.querySelector('[data-review-action]'), null);
});

test('Undo and Redo cross saved typing, a table edit and a comment protecting the last editable paragraph', async t => {
    const fixture = await openWord(t, {
        data: {
            ...objectDocument,
            paragraphs: [...objectDocument.paragraphs, { ...paragraph(3, [run('Appendix', null)], 'Locked.'), style: 'heading1' }],
            layout: { blocks: [...objectDocument.layout.blocks, {}] },
        },
        history: true, objectResponse: updateTableText,
        reviewResponse: ({ text }, current) => ({
            canEdit: false, comments: [comment('1', 0, text, 0, 7)],
            paragraphs: [paragraph(0, current.paragraphs[0].runs, 'Reviewed.'), ...current.paragraphs.slice(1)],
        }),
    });
    const { editor, byId, saves, window } = fixture;
    const cell = () => editor.querySelector('[data-object-edit="text"]');
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    await saveTableText(fixture, 'New cell');
    await typeText(fixture, textNode(fixture, editor, 'First!'), 6, '?');
    byId('add-comment').click();
    draftText(fixture, 'Check this');
    await submitReview(fixture);
    assert.ok(editor.querySelector('[data-comment-id]'));
    assert.equal(editor.contentEditable ?? editor.getAttribute('contenteditable'), 'false');
    assert.equal(byId('undo').disabled, false);
    const heading = byId('outline-items').querySelector('button');
    heading.focus();
    press(fixture, fixture.document.activeElement, 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(fixture.document.activeElement, heading);
    assert.equal(editor.querySelector('[data-comment-id]'), null);
    assert.equal(editor.firstElementChild.textContent, 'First!?');
    press(fixture, fixture.document.activeElement, 'z', { metaKey: true });
    assert.equal(editor.firstElementChild.textContent, 'First!');
    assert.equal(saves.length, 5);
    press(fixture, editor, 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(cell().textContent, 'Editable cell');
    byId('undo').click();
    assert.equal(editor.firstElementChild.textContent, 'First');
    assert.equal(byId('undo').disabled, true);
    byId('redo').click();
    assert.equal(editor.firstElementChild.textContent, 'First!');
    press(fixture, editor, 'z', { shiftKey: true, metaKey: true });
    await setImmediate();
    assert.equal(cell().textContent, 'New cell');
    press(fixture, editor, 'y', { ctrlKey: true });
    assert.equal(editor.firstElementChild.textContent, 'First!?');
    const redo = new window.InputEvent('beforeinput', { inputType: 'historyRedo', cancelable: true, bubbles: true });
    assert.equal(editor.dispatchEvent(redo), false);
    await setImmediate();
    assert.ok(editor.querySelector('[data-comment-id]'));
    assert.equal(byId('redo').disabled, true);
    assert.deepEqual(saves.map(({ body }) => body.restore), [
        undefined, undefined, undefined, undefined, 'proof-5', undefined, 'proof-3', 'proof-8', undefined, 'proof-6',
    ]);
    for (const [index, { body, token }] of saves.entries()) {
        assert.equal(body.version, `revision-${index + 1}`);
        assert.equal(token, `token-${index + 1}`);
        assert.equal(body.history, index < 2 ? undefined : `proof-${index + 1}`);
        if (body.restore) assert.deepEqual(Object.keys(body), ['version', 'history', 'restore']);
    }
});

test('Word restore keeps distinct outline targets and falls back to the editor for an ambiguous heading', async t => {
    const heading = (source, text) => ({ ...paragraph(source, [run(text, 0)]), style: 'heading1' });
    const paragraphs = [heading(0, 'First'), heading(1, 'Second'), heading(2, 'Last'), paragraph(3, [run('Body', 0)])];
    const fixture = await openWord(t, {
        data: { ...reviewable, paragraphs }, history: true,
        reviewResponse: ({ source }) => ({ paragraphs: [paragraphs[0], heading(1, 'First'), paragraphs[2],
            source === 3 ? paragraph(3, [run('Updated', 0)]) : paragraphs[3]] }),
    });
    const { editor, byId, document } = fixture;
    const buttons = () => byId('outline-items').querySelectorAll('button');
    change(fixture, byId('review-mode'), 'suggesting');
    const text = textNode(fixture, editor, 'Second');
    select(fixture, text, 0, text, text.length);
    pasteSuggestion(fixture, 'First');
    press(fixture, editor, 'Enter', { ctrlKey: true });
    await setImmediate();
    const [first, duplicate, last] = buttons();
    assert.equal(first.textContent, duplicate.textContent);
    duplicate.focus();
    press(fixture, document.activeElement, 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(document.activeElement, editor);
    assert.equal(buttons()[1].textContent, 'Second');
    assert.equal(buttons()[2], last);
    last.focus();
    press(fixture, document.activeElement, 'y', { ctrlKey: true });
    await setImmediate();
    assert.equal(document.activeElement, last);
    assert.equal(buttons()[1].textContent, 'First');
    const body = textNode(fixture, editor, 'Body');
    select(fixture, body, 0, body, body.length);
    pasteSuggestion(fixture, 'Updated');
    press(fixture, editor, 'Enter', { ctrlKey: true });
    await setImmediate();
    const second = buttons()[1];
    second.focus();
    press(fixture, second, 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(editor.lastElementChild.textContent, 'Body');
    assert.ok(document.activeElement === second);
    assert.ok(buttons()[1] === second);
});

test('a conflict on restore keeps the current table and blocks further writes', async t => {
    const fixture = await openWord(t, {
        data: objectDocument, history: true, objectResponse: updateTableText,
        beforeSave: number => number === 2 ? conflictResponse() : undefined,
    });
    const { editor, byId, saves } = fixture;
    await saveTableText(fixture, 'Before conflict');
    byId('undo').click();
    await setImmediate();
    assert.equal(saves[1].body.restore, 'proof-2');
    assert.match(editor.textContent, /Before conflict/);
    assert.equal(byId('undo').disabled, true);
    assert.equal(byId('redo').disabled, true);
    assert.equal(byId('save-status').textContent, 'Reload required');
    press(fixture, editor, 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(saves.length, 2);
});

test('a failed paragraph flush leaves the local undo visible and never sends the table restore', async t => {
    const fixture = await openWord(t, {
        data: objectDocument, history: true, objectResponse: updateTableText,
        beforeSave: number => number === 3 ? conflictResponse() : undefined,
    });
    const { editor, byId, saves } = fixture;
    await saveTableText(fixture, 'Keep this table');
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    await saveShortcut(fixture);
    byId('undo').click();
    byId('undo').click();
    await setImmediate();
    assert.equal(saves.length, 3);
    assert.equal(saves[2].body.history, 'proof-3');
    assert.equal(saves[2].body.paragraphs[0].runs[0].text, 'First');
    assert.equal(editor.firstElementChild.textContent, 'First');
    assert.match(editor.textContent, /Keep this table/);
    assert.equal(byId('save-status').textContent, 'Reload required');
    assert.equal(byId('copy-text').hidden, false);
});

test('a new table change replaces abandoned local redo and new typing replaces server redo', async t => {
    const fixture = await openWord(t, { data: objectDocument, history: true, objectResponse: updateTableText });
    const { editor, byId, saves } = fixture;
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    await saveShortcut(fixture);
    select(fixture, textNode(fixture, editor, 'First!'), 0);
    press(fixture, editor, 'Enter', { ctrlKey: true });
    byId('undo').click();
    await saveTableText(fixture, 'Replacement');
    press(fixture, editor.querySelector('[data-object-edit="text"]'), 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(editor.firstElementChild.textContent, 'First!');
    byId('undo').click();
    assert.equal(editor.firstElementChild.textContent, 'First');
    byId('redo').click();
    byId('redo').click();
    await setImmediate();
    assert.match(editor.textContent, /Replacement/);
    byId('undo').click();
    await setImmediate();
    assert.equal(byId('redo').disabled, false);
    await typeText(fixture, textNode(fixture, editor, 'First!'), 6, '?');
    assert.equal(byId('redo').disabled, true);
    assert.equal(saves.length, 5);
});

test('a server reset during the paragraph flush cancels an older restore', async t => {
    const fixture = await openWord(t, {
        data: objectDocument, history: true, objectResponse: updateTableText,
        beforeSave: (number, { body }) => number === 3 ? Response.json({
            ...objectDocument, version: 'reset', paragraphs: JSON.parse(body).paragraphs, historyReset: true,
        }) : undefined,
    });
    const { editor, byId, saves } = fixture;
    await saveTableText(fixture, 'Before reset');
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    await saveShortcut(fixture);
    byId('undo').click();
    byId('undo').click();
    await setImmediate();
    assert.equal(saves.length, 3);
    assert.equal(byId('save-status').textContent, 'Saved');
    assert.equal(byId('undo').disabled, true);
    assert.equal(byId('redo').disabled, false);
    assert.match(editor.textContent, /Before reset/);
});

test('viewing, pending peer updates and a peer refresh prevent server undo', async t => {
    const fixture = await openWord(t, {
        data: { ...objectDocument, presenceScope: collaborative.presenceScope }, history: true,
        objectResponse: updateTableText, fresh: peerRevision,
    });
    const { editor, byId, saves } = fixture;
    await saveTableText(fixture, 'Local');
    change(fixture, byId('review-mode'), 'viewing');
    assert.equal(byId('undo').disabled, true);
    change(fixture, byId('review-mode'), 'editing');
    assert.equal(byId('undo').disabled, false);
    byId('add-comment').click();
    draftText(fixture, 'Keep draft');
    await fixture.advance(5000, peerRevision.version);
    assert.equal(byId('review-text').value, 'Keep draft');
    byId('review-cancel').click();
    assert.equal(byId('undo').disabled, true);
    press(fixture, editor, 'z', { ctrlKey: true });
    await fixture.advance(5000, peerRevision.version);
    assert.match(editor.textContent, /Remote first paragraph/);
    assert.equal(byId('undo').disabled, true);
    assert.equal(saves.length, 1);
});

test('table text applies after flushing an inserted paragraph and uses the remapped source', async t => {
    const fixture = await openWord(t, { data: objectDocument, objectResponse: updateTableText });
    const { editor, byId, document, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 5);
    press(fixture, editor, 'Enter');
    const target = editor.querySelector('[data-object-edit="text"]');
    assert.equal(target.tabIndex, 0);
    assert.equal(target.getAttribute('aria-haspopup'), null);
    target.focus();
    press(fixture, target, ' ');
    assert.equal(byId('object-dialog').open, false);
    assert.equal(byId('word-cell-edit').parentElement, target.closest('td'));
    assert.equal(document.activeElement, byId('word-cell-text'));
    assert.equal(byId('word-cell-text').value, 'Editable cell');
    assert.equal(byId('word-cell-apply').disabled, true);

    objectField(fixture, 'word-cell-text', 'Updated <cell>\nSecond line');
    press(fixture, byId('word-cell-text'), 'Enter');
    await setImmediate();
    assert.deepEqual(saves[1], {
        token: 'token-2',
        body: { version: 'revision-2', objectEdit: { source: 2, tableParagraph: 0, text: 'Updated <cell>\nSecond line' } },
    });
    assert.equal(byId('word-cell-edit').hidden, true, byId('word-cell-error').textContent);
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

test('Word exposes only eligible object actions and preserves drafts on click-away and Back', async t => {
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
    objectField(fixture, 'word-cell-text', 'Unapplied draft');
    const outside = document.querySelector('.library-link');
    assert.equal(outside.dispatchEvent(new window.MouseEvent('click', { bubbles: true, cancelable: true })), false);
    assert.match(byId('word-cell-error').textContent, /before going back/);
    editor.querySelectorAll('td p')[1].click();
    assert.equal(byId('word-cell-edit').hidden, false);
    assert.equal(byId('word-cell-text').value, 'Unapplied draft');
    assert.equal(window.dispatchEvent(new window.Event('beforeunload', { cancelable: true })), false);
    press(fixture, byId('word-cell-text'), 'Escape');
    assert.equal(byId('word-cell-edit').hidden, true);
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
    objectField(fixture, 'word-cell-text', 'Keep this draft');
    await fixture.advance(5000, 'peer-revision');
    assert.equal(reads.length, 1);
    byId('word-cell-apply').click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assert.equal(saves[0].body.version, data.version);
    assert.equal(byId('word-cell-cancel').disabled, true);
    press(fixture, byId('word-cell-text'), 'Escape');
    assert.equal(byId('word-cell-edit').hidden, false);
    pending.resolve(conflictResponse());
    await setImmediate();
    assert.equal(byId('word-cell-edit').hidden, false);
    assert.equal(byId('word-cell-text').value, 'Keep this draft');
    assert.equal(byId('word-cell-text').readOnly, true);
    assert.equal(byId('word-cell-apply').disabled, true);
    assert.match(byId('word-cell-error').textContent, /Review your local edits before reopening/);
    const recovery = byId('editor-recovery');
    editor.ownerDocument.querySelector('[aria-controls="editor-recovery"]').click();
    assert.equal(recovery.open, true);
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /Keep this draft/);
    assert.match(original.value, /Editable cell/);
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
    objectField(fixture, 'word-cell-text', 'Keep this draft');
    byId('word-cell-apply').click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assert.ok(saves[0].body.paragraphs);
    assert.equal(byId('word-cell-edit').hidden, false);
    assert.equal(byId('word-cell-text').value, 'Keep this draft');
    assert.match(byId('word-cell-error').textContent, /This object changed/);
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
                { footnotes: [{ offset: 6, number: '1', text: '<img src=x> Note' }] },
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

test('following a bookmark or outline item focuses the read-only heading without changing the editable paragraph', async t => {
    const data = {
        ...plain,
        paragraphs: [
            paragraph(0, [run('Editable', 0)]),
            paragraph(1, [run('Go to schedule', null)], 'Protected'),
            { ...paragraph(2, [run('Schedule', null)], 'Protected'), style: 'heading1' },
        ],
        layout: { blocks: [{}, { bookmarkLink: 2 }, { bookmark: 2, paragraph: { font: 'Carlito', size: 31 } }] },
    };
    const { editor, byId, window, document } = await openWord(t, { data });
    window.HTMLElement.prototype.scrollIntoView = () => {};
    const outline = byId('outline-items').querySelector('button');
    const heading = editor.querySelector('h1');
    assert.equal(outline.textContent, 'Schedule');
    editor.querySelector('[data-word-link]').click();
    assert.equal(document.activeElement, heading);
    assert.equal(outline.getAttribute('aria-current'), 'location');
    assert.equal(byId('font-size').selectedOptions[0].textContent, '31 pt');
    assert.equal(byId('style-normal').disabled, true);
    assert.equal(byId('style-heading1').getAttribute('aria-pressed'), 'true');
    editor.focus();
    assert.equal(byId('style-normal').disabled, false);
    assert.equal(outline.hasAttribute('aria-current'), false);
    outline.click();
    assert.equal(document.activeElement, heading);
    assert.equal(byId('clear-format').disabled, true);
    assert.equal(editor.firstElementChild.textContent, 'Editable');
});

test('a bookmark with a cached page number preserves the reference text and tab through search', async t => {
    const label = 'First ten working days';
    const data = {
        ...plain,
        paragraphs: [
            paragraph(0, [run('Editable', 0)]),
            paragraph(1, [run(label + '\t12', null)], 'Protected'),
            paragraph(2, [run('Schedule', null)], 'Protected'),
        ],
        layout: { blocks: [{}, { bookmarkLink: 2, paragraph: { dotLeader: 418 } }, { bookmark: 2 }] },
    };
    const fixture = await openWord(t, { data });
    const { editor, byId, window } = fixture;
    window.HTMLElement.prototype.scrollIntoView = () => {};
    byId('find-toggle').click();
    const search = byId('find-text');
    search.value = 'ten';
    search.dispatchEvent(new window.Event('input', { bubbles: true }));
    const link = editor.querySelector('a.word-contents-link');
    assert.equal(link.getAttribute('href'), '#word-bookmark-2');
    assert.equal(link.textContent, label + '\t12');
    assert.equal(link.firstElementChild.textContent, label);
    assert.equal(link.querySelector('.word-contents-tab').textContent, '\t');
    assert.equal(link.lastElementChild.textContent, '12');
    assert.equal(link.querySelector('.find-match, .find-active').textContent, 'ten');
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

function pasteHTML({ window, editor }, html, text = '') {
    const event = new window.Event('paste', { bubbles: true, cancelable: true });
    event.clipboardData = { getData: type => type === 'text/html' ? html : type === 'text/plain' ? text : '' };
    editor.dispatchEvent(event);
    assert.ok(event.defaultPrevented);
}

test('rich paste serializes heading, list and typography without importing clipboard markup', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    pasteHTML(fixture, `<h2 style="font-family: 'Times New Roman', serif; font-size: 24px; color: #369">Title</h2>
        <ol><li><b>One</b></li><li><p><span style="font-size: 13.5pt; background-color: yellow; color: rgb(10, 20, 30)">Two</span></p></li></ol>
        <ul><li><mark><i>Bullet</i></mark></li></ul>`);
    assert.equal(editor.firstElementChild.tagName, 'H2');
    assert.equal(editor.querySelectorAll('[data-list="ordered"]').length, 2);
    assert.equal(editor.querySelectorAll('[data-list="bullet"]').length, 1);
    await saveShortcut(fixture);
    const blocks = saves[0].body.paragraphs;
    assert.deepEqual(blocks.map(p => [p.style, p.list, p.runs.map(r => r.text).join('')]), [
        ['heading2', null, 'Title'], ['normal', 'ordered', 'One'], ['normal', 'ordered', 'Two'],
        ['normal', 'bullet', 'Bullet'], ['normal', null, 'Second'],
    ]);
    assert.deepEqual(blocks[0].runs, [run('Title', null, { font: 'Times New Roman', size: 18, color: '#336699' })]);
    assert.deepEqual(blocks[1].runs, [run('One', null, { bold: true })]);
    assert.deepEqual(blocks[2].runs, [run('Two', null, { size: 13.5, color: '#0a141e', highlight: 'yellow' })]);
    assert.deepEqual(blocks[3].runs, [run('Bullet', null, { italic: true, highlight: 'yellow' })]);
});

test('pasting linked text keeps subscript and superscript but cannot inject a destination', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    pasteHTML(fixture, '<a href="https://example.test"><sup>2</sup></a>' +
        '<span class="word-link" title="javascript:alert(1)" data-paste-link="https://example.test"><sub>3</sub></span>');
    assert.equal(editor.querySelector('.word-link, a, [data-paste-link]'), null);
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[0].runs, [
        run('2', null, { verticalAlign: 'superscript' }), run('3', null, { verticalAlign: 'subscript' }),
    ]);
});

test('script toggles at a caret affect new text without changing adjacent runs', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, byId, status, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 2);
    byId('superscript').click();
    assert.equal(status(), 'saved');
    pasteHTML(fixture, '', '2');
    assert.equal(editor.querySelector('sup').textContent, '2');
    byId('superscript').click();
    pasteHTML(fixture, '', 'x');
    assert.equal(editor.querySelector('sup').textContent, '2');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[0].runs.map(r => [r.text, r.verticalAlign]), [
        ['Fi', undefined], ['2', 'superscript'], ['x', undefined], ['rst', undefined],
    ]);
    select(fixture, textNode(fixture, editor, 'Fi'), 0, textNode(fixture, editor, 'rst'), 1);
    assert.equal(byId('superscript').getAttribute('aria-pressed'), 'mixed');
    assert.equal(byId('subscript').getAttribute('aria-pressed'), 'false');
});

test('paste strips active content, URLs and fabricated editor metadata and only overrides supplied marks', async t => {
    const fixture = await openWord(t);
    const { editor, saves, window } = fixture;
    const requests = [];
    const observer = new window.MutationObserver(() => {});
    observer.observe(window.document.body, { childList: true, subtree: true });
    select(fixture, textNode(fixture, editor, 'Alpha'), 2);
    pasteHTML(fixture, `<style>@import url(https://example.test/a);</style><script>bad()</script>
        <p data-pm-slice='0 0 ["protected",{}]' data-paste-font="forged" onclick="bad()"><img src="https://example.test/p"><a href="javascript:bad()"><span style="font-family:'evil;url(foo)';font-size:5000pt;color:#c00;background:url(https://example.test/bg)">Safe</span></a><svg><text>hidden</text></svg><iframe src="https://example.test/embed"></iframe></p>`);
    for (const record of observer.takeRecords()) for (const node of record.addedNodes) {
        if (node.nodeType === 1 && /(?:https:|javascript:|onclick=|url\()/i.test(node.outerHTML)) requests.push(node.outerHTML);
    }
    observer.disconnect();
    assert.deepEqual(requests, []);
    assert.equal(editor.querySelector('img, a, script, style, svg, iframe, [onclick], [data-paste-font]'), null);
    await saveShortcut(fixture);
    const [block] = saves[0].body.paragraphs;
    assert.equal(block.runs.map(r => r.text).join('').trim(), 'AlSafepha Omega');
    assert.deepEqual(block.runs.find(r => r.text === 'Safe'), run('Safe', null, { ...typography, color: '#cc0000' }));
});

test('Ctrl+Shift+V ignores available HTML and keeps destination typography', async t => {
    const fixture = await openWord(t);
    const { editor, saves, window } = fixture;
    select(fixture, textNode(fixture, editor, 'Alpha'), 2);
    editor.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'V', keyCode: 86, ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true,
    }));
    pasteHTML(fixture, '<h1><b style="color:red">Styled</b></h1>', 'plain');
    await saveShortcut(fixture);
    const [block] = saves[0].body.paragraphs;
    assert.equal(block.style, 'normal');
    assert.equal(block.runs.map(r => r.text).join(''), 'Alplainpha Omega');
    assert.ok(block.runs.filter(r => r.text.includes('plain')).every(r => r.font === 'Calibri' && !r.bold && r.color === '#315b87'));
});

test('paragraph panel follows spacing, preserves edits on dismissal and refuses stale selections', async t => {
    const fixture = await openWord(t, { data: plain });
    const { byId, editor, document, window, saves } = fixture;
    const panel = byId('paragraph-dialog');
    const trigger = byId('line-spacing');
    trigger.getBoundingClientRect = () => new window.DOMRect(80, 60, 32, 32);
    select(fixture, textNode(fixture, editor, 'First'), 2);
    trigger.click();
    byId('paragraph-settings').click();
    assert.ok(panel.matches('dialog[data-editor-panel][open]'));
    assert.equal(panel.style.left, '80px');
    byId('find-toggle').focus();
    assert.equal(panel.open, false);
    assert.equal(document.activeElement, byId('find-toggle'));
    trigger.click();
    byId('paragraph-settings').click();
    change(fixture, byId('paragraph-left'), '12');
    press(fixture, byId('paragraph-left'), 'Escape');
    assert.equal(panel.open, true);
    assert.equal(document.activeElement, byId('paragraph-cancel'));
    select(fixture, textNode(fixture, editor, 'Second'), 1);
    assert.equal(panel.open, true);
    byId('paragraph-apply').click();
    assert.match(byId('paragraph-error').textContent, /selection or document changed/);
    assert.equal(byId('paragraph-left').value, '12');
    assert.equal(editor.lastElementChild.style.marginLeft, '');
    byId('paragraph-cancel').click();
    assert.equal(document.activeElement, editor);
    assert.equal(saves.length, 0);
});

test('pasting block formatting between words keeps both sides outside the heading and list', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, document, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 2);
    pasteHTML(fixture, '<h3>Topic</h3><ul><li><font face="Georgia" size="4" color="#039">Item</font></li></ul>');
    assert.equal(document.getSelection().anchorNode.textContent, 'Item');
    assert.equal(document.getSelection().anchorOffset, 4);
    await saveShortcut(fixture);
    const blocks = saves[0].body.paragraphs;
    assert.deepEqual(blocks.map(p => [p.style, p.list, p.runs.map(r => r.text).join('')]), [
        ['normal', null, 'Fi'], ['heading3', null, 'Topic'], ['normal', 'bullet', 'Item'],
        ['normal', null, 'rst'], ['normal', null, 'Second'],
    ]);
    assert.deepEqual(blocks[2].runs, [run('Item', null, { font: 'Georgia', size: 14, color: '#003399' })]);
});

test('a pending table insert keeps its dimensions when the document caret moves', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, byId, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 2);
    byId('word-insert-table').click();
    const rows = byId('word-table-rows');
    rows.value = '5';
    rows.dispatchEvent(new fixture.window.Event('input', { bubbles: true }));
    await typeText(fixture, textNode(fixture, editor, 'Second'), 6, '!');
    assert.equal(editor.lastElementChild.textContent, 'Second!');
    byId('object-apply').click();
    await setImmediate();
    assert.equal(saves.length, 0);
    assert.equal(rows.value, '5');
    assert.equal(byId('object-dialog').open, true);
    assert.match(byId('object-error').textContent, /insertion point changed/);
    byId('object-cancel').click();
    await saveShortcut(fixture);
    assert.equal(saves[0].body.paragraphs[1].runs.map(r => r.text).join(''), 'Second!');
});

test('Word registers File actions and binds alternate ribbon placements to their original commands', async t => {
    const { document, byId, window } = await openWord(t, { data: plain });
    const ids = [...document.querySelectorAll('[id]')].map(node => node.id);
    assert.deepEqual(ids.filter((id, index) => ids.indexOf(id) !== index), []);
    const { commands } = window.CellBridgeRibbon;
    const tabs = [...document.querySelectorAll('#editor-tab-list [role="tab"]')];
    assert.deepEqual(tabs.map(tab => tab.dataset.tab), ['Home', 'Insert', 'Layout', 'References', 'Review', 'View', 'Table', 'Picture']);
    for (const id of ['print', 'download-copy', 'word-export-html', 'word-export-pdf']) {
        assert.ok(byId(id).closest('.editor-file-menu'));
        assert.equal(commands.get(id).node, byId(id));
    }
    for (const button of document.querySelectorAll('[data-command-ref]')) {
        const id = button.dataset.commandRef;
        assert.equal(commands.get(id).node, byId(id));
        assert.equal(button.disabled, byId(id).disabled);
    }
});

test('Home clipboard preserves formatting on paste and only cuts the successfully copied selection', async t => {
    const fixture = await openWord(t, { data: plain });
    const { window, byId, editor } = fixture;
    const copied = [];
    let incoming = 'Pasted';
    assert.equal(byId('word-paste').disabled, true);
    window.navigator.clipboard = {
        async writeText(text) { copied.push(text); },
        async readText() { return incoming; },
    };
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    byId('word-copy').click();
    await setImmediate();
    assert.deepEqual(copied, ['First']);
    assert.equal(editor.firstElementChild.textContent, 'First');
    byId('word-cut').click();
    await setImmediate();
    assert.deepEqual(copied, ['First', 'First']);
    assert.equal(editor.firstElementChild.textContent, '');
    byId('undo').click();
    assert.equal(editor.firstElementChild.textContent, 'First');
    byId('word-paste').click();
    await setImmediate();
    assert.equal(editor.firstElementChild.textContent, 'Pasted');
    byId('undo').click();
    assert.equal(editor.firstElementChild.textContent, 'First');
    incoming = '<p><strong>Strong</strong><script>hidden</script></p>';
    window.navigator.clipboard.read = async () => [{ types: ['text/html'], getType: () => new Blob([incoming]) }];
    byId('word-paste').click();
    await setImmediate();
    assert.equal(editor.firstElementChild.textContent, 'Strong');
    assert.equal(editor.querySelector('strong').textContent, 'Strong');
    assert.equal(editor.querySelector('script'), null);
    assert.deepEqual(fixture.saves, []);
});

test('Word leaves the document intact when clipboard permission fails or the insertion point moves', async t => {
    const fixture = await openWord(t, { data: plain });
    const { window, byId, editor } = fixture;
    const pending = Promise.withResolvers();
    window.navigator.clipboard = {
        async writeText() { throw new Error('Permission denied'); },
        readText() { return pending.promise; },
    };
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    byId('word-cut').click();
    await setImmediate();
    assert.equal(editor.textContent, 'FirstSecond');
    assert.match(byId('notice-text').textContent, /keyboard shortcut/);
    byId('word-paste').click();
    select(fixture, textNode(fixture, editor, 'Second'), 3);
    pending.resolve('Wrong place');
    await setImmediate();
    assert.equal(editor.textContent, 'FirstSecond');
    assert.equal(byId('undo').disabled, true);
    byId('word-mode-viewing').click();
    assert.equal(byId('word-paste').disabled, true);
    assert.equal(byId('word-cut').disabled, true);
});

test('Word HTML export uses live content, native colors and safe links without editor controls or review annotations', async t => {
    const data = {
        ...reviewable,
        paragraphs: [
            { ...paragraph(0, [run('Heading & text', 0, typography)]), style: 'heading1' },
            { ...paragraph(1, [run('Website', 0, { link: 'https://example.test/a?b=1' })]), list: 'ordered' },
            paragraph(2, [run('Protected text', null)], 'Read only'),
        ],
        comments: [comment('17', 2, 'Private review note', 0, 3)],
    };
    const fixture = await openWord(t, { data });
    const { byId, window, editor, document } = fixture;
    document.body.dataset.pageBackground = 'dark';
    await typeText(fixture, textNode(fixture, editor, 'Heading & text'), 14, '!');
    let file, download;
    window.Blob = Blob;
    window.URL.createObjectURL = blob => { file = blob; return 'blob:export'; };
    window.URL.revokeObjectURL = () => {};
    window.HTMLAnchorElement.prototype.click = function () { download = this.download; };
    byId('word-export-html').click();
    assert.equal(download, 'Imported.html');
    assert.match(file.type, /^text\/html/);
    const html = new window.DOMParser().parseFromString(await file.text(), 'text/html');
    assert.equal(html.querySelector('h1').textContent, 'Heading & text!');
    assert.equal(html.querySelector('h1 [style*="color"]').style.color, 'rgb(49, 91, 135)');
    assert.equal(html.querySelector('ol li a').href, 'https://example.test/a?b=1');
    assert.equal(html.querySelector('button, input, [tabindex], [contenteditable], [data-comment-id], script'), null);
    assert.ok(html.body.textContent.includes('Protected text'));
    assert.doesNotMatch(html.documentElement.outerHTML, /Private review note|token-1|data-page-background/);
    assert.equal(fixture.status(), 'dirty');
    assert.deepEqual(fixture.saves, []);
});

test('Layout fields edit selected paragraphs in points, preserve other settings and undo together', async t => {
    const data = { ...plain, paragraphs: [
        { ...plain.paragraphs[0], settings: { leftTwips: 100, beforeTwips: 180 } },
        { ...plain.paragraphs[1], settings: { leftTwips: 220, afterTwips: 140 } },
    ] };
    const fixture = await openWord(t, { data });
    const { byId, editor, document, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 1, textNode(fixture, editor, 'Second'), 3);
    byId('editor-tab-layout').click();
    const left = byId('word-layout-left');
    assert.equal(left.placeholder, 'Mixed');
    left.focus();
    left.value = '-2.125';
    press(fixture, left, 'Enter');
    assert.equal(document.activeElement, editor);
    assert.equal(left.value, '-2.15');
    assert.equal(document.getSelection().toString(), 'irstSec');
    byId('undo').click();
    assert.equal(left.placeholder, 'Mixed');
    byId('redo').click();
    assert.equal(left.value, '-2.15');
    const before = byId('word-layout-before');
    before.focus();
    before.value = '32';
    press(fixture, before, 'Escape');
    assert.equal(before.placeholder, 'Mixed');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs.map(p => p.settings),
        [{ leftTwips: -43, beforeTwips: 180 }, { leftTwips: -43, afterTwips: 140 }]);
    byId('word-mode-viewing').click();
    assert.equal(left.disabled, true);
    assert.equal(byId('word-paragraph-settings').disabled, true);
});

test('Navigation filters live headings and can switch between search and outline without losing text', async t => {
    const fixture = await openWord(t, { data: { ...plain, paragraphs: plain.paragraphs.map(p => ({ ...p, style: 'heading1' })) } });
    const { byId, editor, window } = fixture;
    const filter = byId('outline-filter');
    const items = [...byId('outline-items').children];
    filter.value = 'cond';
    filter.dispatchEvent(new window.Event('input'));
    assert.deepEqual(items.map(item => item.hidden), [true, false]);
    filter.value = 'none';
    filter.dispatchEvent(new window.Event('input'));
    assert.equal(byId('outline-no-results').hidden, false);
    byId('word-find').click();
    assert.equal(byId('word-heading-list').hidden, true);
    assert.equal(byId('find-panel').hidden, false);
    byId('word-headings').click();
    assert.equal(byId('find-panel').hidden, true);
    assert.equal(filter.value, 'none');
    byId('find-close').click();
    assert.equal(byId('outline').hidden, true);
    assert.equal(editor.textContent, 'FirstSecond');
    assert.deepEqual(fixture.saves, []);
});

test('Layout disables only locked paragraph fields and rejects a stale change after a mode switch', async t => {
    const data = { ...reviewable, paragraphs: [
        { ...plain.paragraphs[0], settingLocks: 5 }, plain.paragraphs[1],
    ] };
    const fixture = await openWord(t, { data });
    const { editor, byId, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 1, textNode(fixture, editor, 'Second'), 3);
    byId('editor-tab-layout').click();
    assert.equal(byId('word-layout-left').disabled, true);
    assert.equal(byId('word-layout-before').disabled, true);
    assert.equal(byId('word-layout-right').disabled, false);
    const after = byId('word-layout-after');
    assert.equal(after.disabled, false);
    const right = byId('word-layout-right');
    right.focus();
    right.value = '10';
    change(fixture, byId('review-mode'), 'viewing');
    change(fixture, right, '10');
    assert.equal(right.disabled, true);
    assert.equal(editor.firstElementChild.style.marginRight, '');
    assert.equal(byId('undo').disabled, true);
    assert.deepEqual(saves, []);
});

test('Review ribbon navigates tracked changes and only accepts a supported change in an editable mode', async t => {
    const change1 = { ...revision('1', 0, 'insert', 'First', 0), canReview: false };
    const change2 = revision('2', 1, 'insert', 'Second', 0);
    const paragraphs = plain.paragraphs.map(p => ({ ...p, readOnly: true, readOnlyReason: 'Tracked change' }));
    const fixture = await openWord(t, {
        data: { ...reviewable, paragraphs, revisions: [change1, change2] },
        reviewResponse: () => ({ paragraphs: [paragraphs[0], plain.paragraphs[1]], revisions: [change1] }),
    });
    const { byId, saves, window } = fixture;
    window.HTMLElement.prototype.scrollIntoView = () => {};
    byId('editor-tab-review').click();
    byId('word-next-change').click();
    assert.equal(byId('review-panel').hidden, false);
    assert.equal(byId('review-position').textContent, '1 of 2');
    assert.equal(byId('word-previous-change').disabled, true);
    assert.equal(byId('word-accept-change').disabled, true);
    byId('word-next-change').click();
    assert.equal(byId('review-position').textContent, '2 of 2');
    assert.equal(byId('word-reject-change').disabled, false);
    byId('word-mode-viewing').click();
    assert.equal(byId('review-mode').value, 'viewing');
    assert.equal(byId('word-accept-change').disabled, true);
    byId('word-mode-editing').click();
    assert.equal(byId('review-position').textContent, '2 of 2');
    byId('word-accept-change').click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assertReviewSave(fixture, 1, { kind: 'accept', id: change2.id, source: 1 });
});

test('Home font steps use neighboring preset sizes, the document selection and undo', async t => {
    const fixture = await openWord(t, { data: {
        ...plain,
        layout: { blocks: [{ paragraph: { font: 'Calibri', size: 9.5 } }, {}] },
    } });
    const { byId, editor, document } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    byId('word-font-grow').click();
    assert.equal(byId('font-size').value, '10');
    assert.equal(document.getSelection().toString(), 'First');
    byId('undo').click();
    assert.equal(byId('font-size').selectedOptions[0].textContent, '9.5 pt');
    byId('word-font-shrink').click();
    assert.equal(byId('font-size').value, '9');
    select(fixture, textNode(fixture, editor, 'First'), 1, textNode(fixture, editor, 'Second'), 3);
    assert.equal(byId('word-font-shrink').disabled, true);
    assert.equal(byId('word-font-grow').disabled, true);
});
