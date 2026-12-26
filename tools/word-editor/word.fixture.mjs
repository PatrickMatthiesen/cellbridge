import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

export const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
export const documentId = '19e24826-d120-4747-9e4b-c67676760c17';
export const apiUrl = `/custom/documents/${documentId}`;
export const markup = (await readFile(new URL('Word.html', assets), 'utf8'))
    .replaceAll('{{documentId}}', documentId)
    .replaceAll('{{apiUrl}}', apiUrl)
    .replaceAll('{{libraryUrl}}', '/custom/library')
    .replaceAll('{{assets}}', '/custom/assets/v1');
export const sessionScript = await readAsset('editor-session.js');
export const toolbarScript = await readFile(new URL('editor-toolbar.js', assets), 'utf8');
export const menuScript = await readFile(new URL('editor-menu.js', assets), 'utf8');
// jsdom does not execute module scripts. Bundle the same entry point in memory.
const { outputFiles: [script] } = await build({
    entryPoints: [fileURLToPath(new URL('word.js', assets))],
    bundle: true,
    format: 'iife',
    write: false,
});
export const run = (text, sourceRun, formatting = {}) => ({
    text, sourceRun, bold: false, italic: false, underline: false, strike: false,
    font: null, size: null, color: null, ...formatting,
});
export const paragraph = (source, runs, readOnlyReason = null) => ({
    source, runs, readOnly: readOnlyReason !== null, readOnlyReason,
    style: 'normal', align: 'left', list: null,
});
export const typography = { font: 'Calibri', size: 14, color: '#315b87' };
export const imported = {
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

export const conflictResponse = () => Response.json({ error: 'The document has changed.' }, { status: 409 });

export async function openWord(t, {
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
    const freshReads = Array.isArray(fresh) ? fresh : [fresh];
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
    window.HTMLDialogElement.prototype.close ??= function () {
        if (!this.open) return;
        this.open = false;
        window.queueMicrotask(() => this.dispatchEvent(new window.Event('close')));
    };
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
            const next = freshReads[reads.length - 2];
            if (next) current = typeof next === 'function' ? await next(options) : next;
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

export function textNode({ document, window }, block, text) {
    const nodes = document.createTreeWalker(block, window.NodeFilter.SHOW_TEXT);
    while (nodes.nextNode()) {
        if (nodes.currentNode.data === text) return nodes.currentNode;
    }
    assert.fail(`Missing text node ${JSON.stringify(text)} in ${JSON.stringify(block.textContent)}`);
}

export function select({ document, window, editor }, start, from, end = start, to = from) {
    editor.focus();
    document.getSelection().setBaseAndExtent(start, from, end, to);
    document.dispatchEvent(new window.Event('selectionchange'));
}

export async function typeText(fixture, node, offset, text, { isComposing = false } = {}) {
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

export async function saveShortcut({ window, editor }) {
    const event = new window.KeyboardEvent('keydown', {
        key: 's', ctrlKey: true, bubbles: true, cancelable: true,
    });
    editor.dispatchEvent(event);
    assert.equal(event.defaultPrevented, true);
    await setImmediate();
}

export function press({ window }, target, key, modifiers = {}) {
    const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers });
    target.dispatchEvent(event);
    assert.ok(event.defaultPrevented, key);
}

export function change({ window }, select, value) {
    select.value = value;
    select.dispatchEvent(new window.Event('change', { bubbles: true }));
}

export function hidePage({ document, window }) {
    Object.defineProperty(document, 'visibilityState', { value: 'hidden' });
    document.dispatchEvent(new window.Event('visibilitychange'));
}

export const plain = {
    ...imported,
    paragraphs: [paragraph(0, [run('First', 0)]), paragraph(1, [run('Second', 0)])],
};

export const reviewable = { ...plain, canReview: true, trackChanges: false, revisions: [], comments: [] };
export const mergeable = { ...reviewable, mergeScope: 'same-document-generation' };
export const remote = {
    ...mergeable,
    version: 'remote-revision',
    csrfToken: 'remote-token',
    paragraphs: [mergeable.paragraphs[0], paragraph(1, [run('Remote second', 0, { bold: true })])],
};
export const collaborative = { ...reviewable, presenceScope: 'word-document-generation' };
export const peerRevision = {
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

export function revision(id, source, kind, text, start, length = text.length) {
    return { id: `${kind}:${id}`, source, kind, text, author: 'Avery', date: null, start, length, canReview: true };
}

export function comment(id, source, text, start, length, parentId = null) {
    return { id, source, parentId, text, author: 'Morgan', date: null, resolved: false, start, length, canReview: true };
}

export function reviewItem({ byId }, kind, id) {
    const panel = byId('review-panel');
    if (panel.hidden) byId('review-toggle').click();
    assert.equal(panel.hidden, false);
    const item = panel.querySelector(`[data-${kind}-id="${id}"]`);
    assert.ok(item, `Missing ${kind} ${id}`);
    return item;
}

export function reviewAction(fixture, category, id, action) {
    const button = reviewItem(fixture, category, id).querySelector(`[data-review-action="${action}"]`);
    assert.ok(button, `Missing ${action} for ${category} ${id}`);
    assert.equal(button.disabled, false);
    button.click();
}

export function draftText({ byId, window }, value) {
    const field = byId('review-text');
    assert.equal(field.closest('form').hidden, false);
    field.value = value;
    field.dispatchEvent(new window.Event('input', { bubbles: true }));
}

export async function submitReview({ byId }) {
    const submit = byId('review-submit');
    assert.equal(submit.disabled, false);
    submit.click();
    await setImmediate();
}

export function assertReviewSave({ saves }, number, review) {
    assert.deepEqual(saves[number - 1], {
        token: `token-${number}`,
        body: { version: `revision-${number}`, review },
    });
}

export function pasteSuggestion({ editor, window }, text) {
    const event = new window.Event('paste', { bubbles: true, cancelable: true });
    event.clipboardData = { getData: type => type === 'text/plain' ? text : '' };
    editor.dispatchEvent(event);
    assert.equal(event.defaultPrevented, true);
}

export function wordCommands({ window, document }) {
    const detail = { items: [], suggested: [], origin: document.activeElement };
    document.dispatchEvent(new window.CustomEvent('editorcommands', { detail }));
    return detail;
}
