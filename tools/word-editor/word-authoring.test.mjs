import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const markup = (await readFile(new URL('Word.html', assets), 'utf8'))
    .replaceAll('{{apiUrl}}', '/word')
    .replaceAll('{{libraryUrl}}', '/library');
const sessionScript = await readAsset('editor-session.js');
const menuScript = await readFile(new URL('editor-menu.js', assets), 'utf8');
const toolbarScript = await readFile(new URL('editor-toolbar.js', assets), 'utf8');
const { outputFiles: [script] } = await build({
    entryPoints: [fileURLToPath(new URL('word.js', assets))],
    bundle: true,
    format: 'iife',
    write: false,
});

const run = text => ({ text, sourceRun: 0 });
const paragraph = (source, text, readOnly = false) => ({
    source, runs: [run(text)], style: 'normal', align: 'left', readOnly,
});
const cell = (text, tableParagraph, rowSpan = 1, colSpan = 1) => ({
    rowSpan, colSpan, paragraphs: [{
        style: 'normal', align: 'left', offset: 0, tableParagraph, runs: [run(text)], canEditText: true,
    }],
});
const table = {
    canEditStructure: true, columns: [1200, 1440, 1440], rows: [
        { cells: [cell('Merged', 0, 2, 2), cell('Top right', 1)] },
        { heightTwips: 600, cells: [cell('Bottom right', 2)] },
    ],
};
const uploadedPng = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9WlGq6sAAAAASUVORK5CYII=';
const originalPicture = {
    canEdit: true, width: 120, height: 60, alt: 'Original picture', align: 'left',
    dataUrl: 'data:image/png;base64,AA==',
};

async function openWord(t, {
    loadToolbar = false, canEdit = true, canWrite, canEditStructure = true, initialTable = table, initialPicture, decodeImage, respond, viewport, content,
    canEditPageSetup = true, page = { width: 600, height: 800, top: 50, right: 50, bottom: 50, left: 50 },
} = {}) {
    const { window } = new JSDOM(markup, { url: 'https://cellbridge.test/edit', runScripts: 'outside-only' });
    closeAfterTest(t, window);
    const { document } = window;
    const byId = id => document.getElementById(id);
    const requests = [];
    let revision = {
        name: 'Authoring.docx', canEdit, canWrite, canEditPageSetup, csrfToken: 'token-1', version: 'v1',
        paragraphs: [
            paragraph(0, 'First'), paragraph(1, 'Merged Top right Bottom right', true),
            paragraph(2, initialPicture ? '' : 'Last', Boolean(initialPicture)),
        ],
        layout: {
            page,
            blocks: [{}, { table: { ...initialTable, canEditStructure } }, initialPicture ? { picture: initialPicture } : {}],
        },
        ...content,
    };
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.ResizeObserver = class { observe() {} };
    if (viewport) window.visualViewport = Object.assign(new window.EventTarget(), viewport);
    window.HTMLDialogElement.prototype.showModal ??= function () { this.open = true; };
    window.HTMLDialogElement.prototype.close ??= function () { this.open = false; };
    window.TextEncoder = TextEncoder;
    window.Range.prototype.getBoundingClientRect = () => new window.DOMRect();
    window.Range.prototype.getClientRects = () => [];
    window.Image = class {
        naturalWidth = 1000;
        naturalHeight = 500;
        set src(url) { if (decodeImage) decodeImage(this, url); else this.onload(); }
        removeAttribute(name) { assert.equal(name, 'src'); }
    };
    window.fetch = async (url, options) => {
        assert.equal(url, '/word');
        if (!options.method) return Response.json(revision);
        const body = JSON.parse(options.body);
        requests.push({ ...body, token: options.headers['X-CellBridge-CSRF'] });
        const response = await respond?.(body, revision);
        if (response instanceof Response) return response;
        revision = { ...revision, ...response, version: `v${requests.length + 1}`, csrfToken: `token-${requests.length + 1}` };
        return Response.json(revision);
    };
    window.eval(sessionScript);
    window.eval(menuScript);
    if (loadToolbar) window.eval(toolbarScript);
    window.eval(script.text);
    await setImmediate();
    const editor = document.querySelector('.ProseMirror');
    assert.ok(editor, byId('notice-text').textContent);
    return {
        window, document, byId, editor, requests,
        click: id => byId(id).click(),
        async submit() {
            byId('object-form').dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true }));
            await setImmediate();
        },
        input(id, value, type = 'input') {
            byId(id).value = value;
            byId(id).dispatchEvent(new window.Event(type, { bubbles: true }));
        },
        selectCell(row, column) {
            const cell = editor.querySelector(`[data-word-cell][data-row="${row}"][data-column="${column}"]`);
            assert.ok(cell, `Missing logical cell ${row}, ${column}`);
            cell.click();
            return cell;
        },
        chooseFile(bytes, type = 'image/png', name = 'image') {
            const input = byId('word-picture-file');
            Object.defineProperty(input, 'files', {
                configurable: true, value: [new window.File([bytes], name, { type })],
            });
            input.dispatchEvent(new window.Event('change', { bubbles: true }));
        },
    };
}

function reviewLocalObjectEdits({ byId }) {
    byId('object-dialog').querySelector('[aria-controls="editor-recovery"]').click();
    const dialog = byId('editor-recovery');
    assert.equal(dialog.open, true);
    return dialog;
}

function menuItem({ byId }, name) {
    const item = [...byId('word-object-menu').querySelectorAll('[role="menuitem"]')]
        .find(button => button.getAttribute('aria-label') === name);
    assert.ok(item, `Missing menu item: ${name}`);
    return item;
}

function tableAction({ document }, action) {
    return document.querySelector(`[data-table-action="${action}"]`);
}

function rightClick({ window }, target) {
    const event = new window.MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 100, clientY: 100 });
    target.dispatchEvent(event);
    return event.defaultPrevented;
}

function tablePointer({ window }, target, type, clientX, clientY) {
    const event = new window.MouseEvent(type, { bubbles: true, cancelable: true, clientX, clientY, detail: 1 });
    Object.defineProperty(event, 'pointerId', { value: 1 });
    target.dispatchEvent(event);
    return event.defaultPrevented;
}

async function insertParagraph({ editor, window, byId }) {
    editor.focus();
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    await setImmediate();
    assert.equal(byId('save-status').dataset.state, 'dirty');
}

function wordCommands({ window, document }) {
    const detail = { items: [], suggested: [], origin: document.activeElement };
    document.dispatchEvent(new window.CustomEvent('editorcommands', { detail }));
    return detail;
}

test('Word commands target the focused table cell or picture and respect unavailable actions', async t => {
    const word = await openWord(t, { loadToolbar: true, initialPicture: originalPicture });
    const { editor, byId, document, requests, window } = word;
    const { commands } = window.CellBridgeRibbon;
    const tableTab = byId('editor-tab-table');
    const pictureTab = byId('editor-tab-picture');
    assert.equal(tableTab.hidden, true);
    assert.equal(pictureTab.hidden, true);
    assert.match(wordCommands(word).reason(byId('word-table-layout')), /table cell/);
    editor.querySelector('[data-table-paragraph="2"]').focus();
    assert.equal(tableTab.hidden, false);
    const { items, suggested, reason } = wordCommands(word);
    const split = commands.get('word-table-split');
    assert.equal(split.isDisabled(), true);
    assert.match(reason(split.node), /merged cell/);
    assert.ok(!items.some(item => commands.get(item.id)), 'The palette must not duplicate native commands');
    const row = commands.get('word-table-rowAfter');
    assert.ok(suggested.includes(row.id));
    assert.equal(row.submenu, false);
    tableTab.click();
    assert.equal(row.node.closest('[hidden]'), null);
    row.node.click();
    assert.equal(byId('object-dialog').open, false);
    await setImmediate();
    assert.deepEqual(requests[0].tableEdit, { kind: 'insertRow', row: 2, column: 2, source: 1 });
    const picture = editor.querySelector('img[data-object-edit="picture"]');
    picture.click();
    assert.equal(byId('object-dialog').open, true);
    byId('object-cancel').click();
    assert.equal(document.activeElement, picture);
    assert.equal(pictureTab.hidden, false);
    assert.equal(tableTab.hidden, true);
    assert.equal(row.isDisabled(), true);
    pictureTab.click();
    assert.ok(picture.hasAttribute('data-picture-selected'));
    assert.equal(byId('word-picture-name').disabled, true);
    assert.equal(byId('word-remove-picture').disabled, true);
    byId('word-picture-alt-command').click();
    assert.equal(document.activeElement, byId('object-alt'));
    byId('object-cancel').click();
    byId('word-replace-picture').click();
    assert.equal(document.activeElement, byId('word-picture-file'));
    assert.equal(byId('object-alt').value, originalPicture.alt);
    assert.equal(requests.length, 1);
    byId('object-cancel').click();
    editor.focus();
    assert.equal(picture.hasAttribute('data-picture-selected'), false);
    assert.equal(pictureTab.hidden, true);
});

test('Word commands open only supported page stories and preserve the other page settings', async t => {
    const page = { width: 600, height: 800, top: 50, right: 50, bottom: 50, left: 50, headerText: '' };
    const word = await openWord(t, { page });
    assert.equal(word.byId('word-edit-footer').disabled, true);
    word.click('word-edit-header');
    assert.equal(word.document.activeElement, word.byId('word-page-header'));
    word.input('word-page-header', 'Quarterly update');
    await word.submit();
    assert.deepEqual(word.requests[0].pageSetup, { ...page, headerText: 'Quarterly update' });
});

test('Word commands leave a pending cell draft in place', async t => {
    const word = await openWord(t);
    const { editor, byId, requests } = word;
    editor.querySelector('[data-table-paragraph="1"]').focus();
    const insert = byId('word-table-columnAfter');
    assert.equal(insert.disabled, false);
    editor.querySelector('[data-table-paragraph="1"]').click();
    word.input('word-cell-text', 'Unsaved cell text');
    const { items, reason } = wordCommands(word);
    assert.match(reason(byId('word-link')), /Finish the current edit/);
    assert.ok(!items.some(item => item.navigate || item.id === insert.id));
    assert.equal(insert.disabled, true);
    insert.click();
    assert.equal(byId('object-dialog').open, false);
    assert.equal(byId('word-cell-text').value, 'Unsaved cell text');
    assert.deepEqual(requests, []);
});

function linkedContents() {
    return {
        paragraphs: [
            paragraph(0, 'Intro'), paragraph(1, '01    Start\t2', true), paragraph(2, '02    Plan\t3', true),
            { ...paragraph(3, 'First days'), style: 'heading1' },
            { ...paragraph(4, 'Plan'), style: 'heading1' },
            paragraph(5, 'Figure 1. Routes', true), { ...paragraph(6, 'Schedule'), style: 'heading2' },
        ],
        layout: { blocks: [
            {},
            { bookmarkLink: 3, paragraph: { dotLeader: 418 }, reference: { kind: 'entry', text: '01    Start', target: 3, page: 2 } },
            { bookmarkLink: 4, paragraph: { dotLeader: 418 }, reference: { kind: 'entry', text: '02    Plan', target: 4, page: 3 } },
            { bookmark: 3, reference: { kind: 'heading', text: 'First days' } },
            { bookmark: 4, reference: { kind: 'heading', text: 'Plan' } },
            { reference: { kind: 'caption', prefix: 'Figure ', number: 1, text: '. Routes' } }, {},
        ] },
    };
}

test('The Word command palette inserts a TOC from headings without a prompt', async t => {
    const word = await openWord(t, { content: {
        paragraphs: [{ ...paragraph(0, 'Scope'), style: 'heading1' }], layout: { blocks: [{}] },
    } });
    const { document, window, byId, requests } = word;
    window.Element.prototype.getClientRects = function () {
        return this.closest('[hidden], [inert]') ? [] : [new window.DOMRect(0, 0, 32, 32)];
    };
    for (const script of ['editor-toolbar.js', 'editor-commands.js']) {
        window.eval(await readFile(new URL(script, assets), 'utf8'));
    }
    document.querySelector('.editor-command-trigger').click();
    const query = document.querySelector('.editor-command-input');
    query.value = 'insert toc';
    query.dispatchEvent(new window.Event('input', { bubbles: true }));
    const result = document.querySelector('#editor-command-results [role="option"]');
    assert.match(result.textContent, /Insert table of contents/i);
    result.click();
    await setImmediate();
    assert.equal(byId('object-dialog').open, false);
    assert.deepEqual(requests[0].referenceEdit, { kind: 'setContents', source: -1,
        entries: [{ target: 0, text: 'Scope' }] });
});

test('Contents links navigate independently of editing the label, destination, and page with undo', async t => {
    const word = await openWord(t, { content: linkedContents(), respond: () => ({ history: 'contents-proof' }) });
    const { editor, byId, document, requests, window } = word;
    const link = editor.querySelector('a.word-contents-link');
    const heading = byId('word-bookmark-3');
    heading.scrollIntoView = () => {};
    link.click();
    assert.equal(document.activeElement, editor);
    assert.ok(heading.contains(document.getSelection().anchorNode));
    assert.equal(byId('object-dialog').open, false);
    const button = link.parentElement.querySelector('.word-edit-reference');
    button.focus();
    assert.ok(wordCommands(word).suggested.includes('word-edit-entry'));
    button.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    assert.ok(byId('object-dialog').matches('[open][data-editor-panel]'));
    assert.equal(document.activeElement, byId('word-reference-text'));
    assert.equal(byId('word-reference-text').value, '01    Start');
    const choices = byId('word-reference-target').options;
    assert.equal(choices[1].text, 'Plan');
    word.input('word-reference-target', choices[1].value);
    word.click('word-reference-sync');
    assert.equal(byId('word-reference-text').value, '01    Plan');
    word.input('word-reference-page', '0');
    await word.submit();
    assert.equal(requests.length, 0);
    word.input('word-reference-page', '12');
    word.input('word-reference-text', '01    New plan');
    assert.equal(byId('word-reference-manage').disabled, true);
    editor.focus();
    assert.equal(byId('object-dialog').open, true);
    await word.submit();
    assert.deepEqual(requests, [{ version: 'v1', token: 'token-1',
        referenceEdit: { kind: 'editEntry', source: 1, text: '01    New plan', target: 4, page: 12 } }]);
    assert.equal(byId('object-dialog').open, false);
    assert.ok(document.activeElement.matches('.word-edit-reference'));
    word.click('undo');
    await setImmediate();
    assert.equal(requests[1].restore, 'contents-proof');
});

test('Linked headings use ordinary typing and undo while a saved contents label refreshes in place', async t => {
    const word = await openWord(t, { content: linkedContents(), respond: ({ paragraphs }, revision) => {
        const layout = structuredClone(revision.layout);
        layout.blocks[4].reference.text = 'Schedule update';
        layout.blocks[2].reference.text = '02    Schedule update';
        paragraphs[2].runs = [run('02    Schedule update\t3')];
        return { paragraphs, layout };
    } });
    const { editor, byId, requests, document } = word;
    const heading = byId('word-bookmark-4');
    editor.focus();
    heading.click();
    assert.equal(heading.matches('h1:not([contenteditable=false])'), true);
    assert.equal(heading.querySelector('button'), null);
    assert.equal(byId('object-dialog').open, false);
    const text = document.createTreeWalker(heading, 4).nextNode();
    text.data = 'Schedule update';
    document.getSelection().collapse(text, text.length);
    await setImmediate();
    word.click('save');
    await setImmediate();
    assert.equal(requests[0].paragraphs[4].runs.map(r => r.text).join(''), 'Schedule update');
    assert.equal(requests[0].referenceEdit, undefined);
    assert.equal(byId('word-bookmark-4'), heading);
    assert.equal(editor.querySelector('[data-word-link="4"]').textContent, '02    Schedule update\t3');
    assert.equal(byId('save-status').dataset.state, 'saved');
    word.click('undo');
    assert.equal(byId('word-bookmark-4').textContent, 'Plan');
    assert.equal(byId('save-status').dataset.state, 'dirty');
});

test('Updating contents drops demoted headings and picks up native heading levels without a prompt', async t => {
    const content = linkedContents();
    content.paragraphs[4].style = 'normal';
    content.layout.blocks[4] = { bookmark: 4 };
    content.layout.blocks[0] = { paragraph: { outlineLevel: 5 } };
    const word = await openWord(t, { content });
    word.click('word-contents');
    await setImmediate();
    assert.equal(word.byId('object-dialog').open, false);
    assert.deepEqual(word.requests[0].referenceEdit, { kind: 'setContents', source: 1, entries: [
        { target: 0, text: 'Intro' }, { target: 3, text: '01    Start', page: 2 },
        { target: 6, text: 'Schedule' },
    ] });
});

test('one-click contents update follows changed levels without replacing custom indents or labels', async t => {
    const content = linkedContents();
    content.paragraphs[6].style = 'normal';
    content.layout.blocks[1].paragraph.styleId = 'ContentsRow';
    Object.assign(content.layout.blocks[2].paragraph, { styleId: 'ContentsRow', left: 17 });
    for (const index of [3, 4]) content.layout.blocks[index].paragraph = { outlineLevel: 3 };
    const word = await openWord(t, { content });
    word.click('word-contents');
    await setImmediate();
    assert.deepEqual(word.requests[0].referenceEdit, { kind: 'setContents', source: 1, entries: [
        { target: 3, text: '01    Start', page: 2, refreshLevel: true },
        { target: 4, text: '02    Plan', page: 3 },
    ] });
});

function captionKey({ window, document }, key, options) {
    document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', {
        key, bubbles: true, cancelable: true, ...options,
    }));
}

test('Caption commands edit both sides of the cached number in place and preserve server undo', async t => {
    const word = await openWord(t, { content: linkedContents(), respond({ referenceEdit }) {
        const content = linkedContents();
        if (referenceEdit) {
            const { prefix, text } = referenceEdit;
            Object.assign(content.layout.blocks[5].reference, { prefix, text });
            content.paragraphs[5] = paragraph(5, prefix + '1' + text, true);
        }
        return { ...content, history: referenceEdit ? 'before-caption' : 'after-caption' };
    } });
    const { editor, byId, requests, document } = word;
    const caption = editor.querySelector('[data-word-reference="caption"]');
    assert.equal(caption.querySelector('button'), null);
    caption.focus();
    wordCommands(word).items.find(item => item.id === 'word-edit-caption').run();
    const prefix = byId('word-caption-prefix');
    const text = byId('word-caption-text');
    assert.equal(byId('object-dialog').open, false);
    assert.ok(caption.contains(prefix) && caption.contains(text));
    assert.equal(document.activeElement, text);
    assert.equal(prefix.value, 'Figure ');
    assert.equal(byId('word-caption-number').textContent, '1');
    assert.equal(byId('word-caption-number').getAttribute('contenteditable'), 'false');
    assert.equal(text.value, '. Routes');
    captionKey(word, 'Tab', { shiftKey: true });
    assert.equal(document.activeElement, prefix);
    word.input(prefix.id, 'Map ');
    captionKey(word, 'Tab');
    assert.equal(document.activeElement, text);
    assert.equal(byId('save-status').textContent, 'Draft');
    word.input(text.id, '. Site access');
    captionKey(word, 'Enter', { isComposing: true });
    assert.equal(text.readOnly, false);
    captionKey(word, 'Enter');
    assert.equal(text.readOnly, true);
    await setImmediate();
    assert.deepEqual(requests[0].referenceEdit, { kind: 'editCaption', source: 5, prefix: 'Map ', text: '. Site access' });
    assert.equal(editor.querySelector('[data-word-reference="caption"]').textContent, 'Map 1. Site access');
    word.click('undo');
    await setImmediate();
    assert.equal(requests[1].restore, 'before-caption');
    assert.equal(editor.querySelector('[data-word-reference="caption"]').textContent, 'Figure 1. Routes');
});

test('Click positions the caption caret, Escape restores formatted text and double-click commits on blur', async t => {
    const content = {
        paragraphs: Array.from({ length: 29 }, (_, source) => paragraph(source, 'Body')),
        layout: { blocks: Array.from({ length: 29 }, () => ({})) },
    };
    const captionParagraph = paragraph(29, 'Figure 12. Routes', true);
    captionParagraph.runs[0].italic = true;
    content.paragraphs.push(captionParagraph);
    content.layout.blocks.push({ reference: { kind: 'caption', prefix: 'Figure ', number: 12, text: '. Routes' } });
    const word = await openWord(t, { content });
    const { window, document, editor, byId, requests } = word;
    const caption = editor.querySelector('[data-word-reference="caption"]');
    const preview = caption.innerHTML;
    document.caretPositionFromPoint = () => ({ offsetNode: caption.firstChild.firstChild, offset: 2 });
    caption.dispatchEvent(new window.MouseEvent('click', { bubbles: true, detail: 1 }));
    const prefix = byId('word-caption-prefix');
    assert.equal(document.activeElement, prefix);
    assert.equal(prefix.selectionStart, 2);
    word.input(prefix.id, 'Map ');
    assert.equal(window.dispatchEvent(new window.Event('beforeunload', { cancelable: true })), false);
    captionKey(word, 'Escape');
    assert.equal(caption.innerHTML, preview);
    assert.equal(window.dispatchEvent(new window.Event('beforeunload', { cancelable: true })), true);
    caption.dispatchEvent(new window.MouseEvent('dblclick', { bubbles: true }));
    assert.equal(document.activeElement, byId('word-caption-text'));
    word.input('word-caption-text', '');
    prefix.focus();
    assert.equal(prefix.readOnly, false);
    word.input(prefix.id, '');
    assert.equal(byId('word-caption-number').textContent, '12');
    byId('find-toggle').focus();
    await setImmediate();
    assert.equal(document.activeElement, byId('find-toggle'));
    assert.equal(requests.length, 1);
    assert.deepEqual(requests[0].referenceEdit, { kind: 'editCaption', source: 29, prefix: '', text: '' });
});

test('Caption validation follows the invalid field and clears when corrected', async t => {
    const word = await openWord(t, { content: linkedContents() });
    const { editor, byId, document, requests } = word;
    editor.querySelector('[data-word-reference="caption"]').focus();
    captionKey(word, 'Enter');
    const prefix = byId('word-caption-prefix');
    const text = byId('word-caption-text');
    const error = byId('word-caption-error');
    word.input(prefix.id, 'Bad\tlabel');
    captionKey(word, 'Enter');
    assert.equal(document.activeElement, prefix);
    assert.equal(prefix.getAttribute('aria-invalid'), 'true');
    assert.match(error.textContent, /before figure number/);
    word.input(text.id, 'x'.repeat(2049));
    assert.match(error.textContent, /before figure number/);
    word.input(prefix.id, 'Map ');
    assert.equal(prefix.hasAttribute('aria-invalid'), false);
    assert.equal(error.textContent, '');
    captionKey(word, 'Enter');
    assert.equal(document.activeElement, text);
    assert.match(error.textContent, /after figure number/);
    assert.equal(requests.length, 0);
    word.input(text.id, '. Updated');
    assert.equal(error.textContent, '');
    captionKey(word, 'Enter');
    await setImmediate();
    assert.equal(requests.length, 1);
});

test('Caption saves flush body edits and reject stale references or lost access', async t => {
    for (const change of ['moved', 'stale', 'readOnly']) {
        const word = await openWord(t, { content: linkedContents(), respond({ paragraphs }, revision) {
            if (!paragraphs) return;
            const blocks = paragraphs.map(({ source }) => structuredClone(revision.layout.blocks[source] ?? {}));
            if (change === 'stale') blocks[6].reference.number++;
            return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })),
                layout: { blocks }, canWrite: change !== 'readOnly' };
        } });
        await insertParagraph(word);
        word.editor.querySelector('[data-word-reference="caption"]').click();
        word.input('word-caption-text', '. Updated');
        captionKey(word, 'Enter');
        await setImmediate();
        assert.ok(word.requests[0].paragraphs);
        if (change === 'moved') {
            assert.deepEqual(word.requests[1], { token: 'token-2', version: 'v2',
                referenceEdit: { kind: 'editCaption', source: 6, prefix: 'Figure ', text: '. Updated' } });
        } else {
            assert.equal(word.requests.length, 1);
            assert.ok(word.editor.contains(word.byId('word-caption-text')));
            assert.equal(word.byId('word-caption-text').readOnly, true);
            assert.match(word.byId('word-caption-error').textContent, /no longer editable/);
            captionKey(word, 'Escape');
            assert.equal(word.editor.contains(word.byId('word-caption-text')), false);
        }
    }
});

test('Contents manager opens from a later entry and stages reorder, removal and adding an ordinary heading', async t => {
    const word = await openWord(t, { content: linkedContents() });
    const { editor, byId, requests, window } = word;
    editor.querySelectorAll('[data-word-reference="entry"] .word-edit-reference')[1].click();
    word.click('word-reference-manage');
    const rows = byId('word-contents-rows');
    assert.equal(rows.children.length, 2);
    assert.equal(byId('word-contents-heading').selectedOptions[0].text, 'Schedule');
    word.click('word-contents-append');
    rows.children[2].querySelector('[data-move="up"]').click();
    rows.children[0].querySelector('[data-move="remove"]').click();
    const [label, page] = rows.children[0].querySelectorAll('input');
    label.value = 'Annex';
    page.value = '15';
    page.dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.equal(requests.length, 0);
    await word.submit();
    assert.deepEqual(requests[0].referenceEdit, { kind: 'setContents', source: 1, entries: [
        { target: 6, text: 'Annex', page: 15 }, { target: 4, text: '02    Plan', page: 3 },
    ] });
    word.click('word-contents-options');
    while (rows.firstElementChild) rows.firstElementChild.querySelector('[data-move="remove"]').click();
    assert.equal(byId('object-apply').textContent, 'Remove table');
    await word.submit();
    assert.deepEqual(requests[1].referenceEdit, { kind: 'setContents', source: 1, entries: [] });
});

test('Refresh contents uses browser pages and keeps manual numbering, spacing and unknown cached pages', async t => {
    const word = await openWord(t, { content: linkedContents() });
    const { byId, document, requests, window, editor } = word;
    const frame = document.createElement('div');
    frame.className = 'word-page-frame';
    frame.getBoundingClientRect = () => new window.DOMRect(0, 0, 600, 800);
    editor.before(frame);
    byId('word-bookmark-3').getBoundingClientRect = () => new window.DOMRect(0, 700, 500, 48);
    word.click('word-contents-options');
    word.click('word-contents-refresh');
    await word.submit();
    assert.deepEqual(requests[0].referenceEdit, { kind: 'setContents', source: 1, entries: [
        { target: 3, text: '01    First days', page: 1 }, { target: 4, text: '02    Plan', page: 3 },
        { target: 6, text: 'Schedule' },
    ] });
});

test('Insert contents on a plain document resolves heading sources after pending text saves', async t => {
    const content = { paragraphs: [paragraph(0, 'Intro'), { ...paragraph(1, 'Start'), style: 'heading3' }],
        layout: { blocks: [{}, {}] } };
    const word = await openWord(t, { content, respond: ({ paragraphs }) =>
        paragraphs && { paragraphs: paragraphs.map((item, source) => ({ ...item, source })) } });
    await insertParagraph(word);
    word.click('word-contents');
    await setImmediate();
    assert.equal(word.byId('object-dialog').open, false);
    assert.ok(word.requests[0].paragraphs);
    assert.deepEqual(word.requests[1], { token: 'token-2', version: 'v2',
        referenceEdit: { kind: 'setContents', source: -1, entries: [{ target: 2, text: 'Start' }] } });
});

test('Updating contents pages keeps custom labels and order when an earlier body save moves all sources', async t => {
    const word = await openWord(t, { content: linkedContents(), respond: ({ paragraphs }, revision) => {
        if (!paragraphs) return;
        const blocks = paragraphs.map(({ source }) => structuredClone(revision.layout.blocks[source] ?? {}));
        for (const { reference } of blocks) {
            if (reference?.kind === 'entry') reference.target++;
        }
        return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { blocks } };
    } });
    const { editor, window, byId, requests, document } = word;
    await insertParagraph(word);
    const frame = document.createElement('div');
    frame.className = 'word-page-frame';
    frame.getBoundingClientRect = () => new window.DOMRect(0, 0, 600, 800);
    editor.before(frame);
    byId('word-bookmark-3').getBoundingClientRect = () => new window.DOMRect(0, 700, 500, 48);
    word.click('word-contents-options');
    byId('word-contents-rows').querySelector('[data-move="down"]').click();
    word.click('word-contents-pages');
    await word.submit();
    assert.ok(requests[0].paragraphs);
    assert.deepEqual(requests[1].referenceEdit, { kind: 'setContents', source: 2, entries: [
        { target: 5, text: '02    Plan', page: 3 }, { target: 4, text: '01    Start', page: 1 },
    ] });
});

test('An offline contents draft stays open for recovery and can be retried online', async t => {
    const word = await openWord(t, { content: linkedContents() });
    const { editor, byId, requests, window } = word;
    editor.querySelector('[data-word-reference="entry"] .word-edit-reference').click();
    word.input('word-reference-text', 'Arrival');
    let online = false;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    window.dispatchEvent(new window.Event('offline'));
    await word.submit();
    assert.equal(requests.length, 0);
    assert.match(byId('object-error').textContent, /offline/);
    const recovery = reviewLocalObjectEdits(word);
    assert.match(recovery.querySelector('textarea').value, /Arrival/);
    recovery.close();
    online = true;
    window.dispatchEvent(new window.Event('online'));
    await word.submit();
    assert.deepEqual(requests[0].referenceEdit, { kind: 'editEntry', source: 1, target: 3, page: 2, text: 'Arrival' });
    assert.equal(byId('object-dialog').open, false);
});

test('Stale references after a body save block the second request and keep the draft available', async t => {
    const word = await openWord(t, { content: linkedContents(), respond: ({ paragraphs }) => ({
        paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { blocks: [] },
    }) });
    await insertParagraph(word);
    word.click('word-contents-options');
    word.click('word-contents-refresh');
    await word.submit();
    assert.equal(word.requests.length, 1);
    assert.match(word.byId('object-error').textContent, /references changed/);
    assert.equal(word.byId('object-apply').disabled, true);
    assert.match(reviewLocalObjectEdits(word).querySelector('textarea').value, /01    First days/);
});

test('Inline caption drafts survive a lock, allow retry and stay recoverable after conflict', async t => {
    const word = await openWord(t, { content: linkedContents(),
        respond: () => new Response(null, { status: word.requests.length === 1 ? 423 : 409 }) });
    word.editor.querySelector('[data-word-reference="caption"]').click();
    word.input('word-caption-text', '. New route');
    const input = word.byId('word-caption-text');
    input.blur();
    await setImmediate();
    assert.match(word.byId('word-caption-error').textContent, /locked/);
    assert.equal(input.readOnly, false);
    assert.equal(word.document.activeElement, input);
    captionKey(word, 'Enter');
    await setImmediate();
    assert.equal(input.readOnly, true);
    assert.equal(word.byId('object-dialog').open, false);
    const button = word.document.querySelector('.editor-recovery-action button');
    assert.equal(button.parentElement.hidden, false);
    button.click();
    assert.equal(word.requests.length, 2);
    const [local, original] = word.byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Figure 1\. New route/);
    assert.match(original.value, /Figure 1\. Routes/);
});

test('Contents and reference editing honor permissions and require headings for insertion', async t => {
    for (const flags of [{ canEdit: false }, { canWrite: false }, { trackChanges: true }]) {
        const word = await openWord(t, { content: { ...linkedContents(), ...flags } });
        assert.equal(word.byId('word-contents').disabled, true);
        assert.equal(word.editor.querySelector('.word-edit-reference'), null);
        assert.equal(word.editor.querySelector('[data-word-reference="caption"]'), null);
        assert.ok(word.editor.querySelector('a.word-contents-link'));
    }
    const empty = await openWord(t);
    empty.click('word-contents');
    await setImmediate();
    assert.match(empty.byId('notice-text').textContent, /heading style/);
    assert.equal(empty.byId('object-dialog').open, false);
    empty.click('word-contents-options');
    assert.match(empty.byId('word-contents-summary').textContent, /Heading 1/);
    assert.equal(empty.byId('object-apply').disabled, true);
});

test('Page setup opens above the page controls and preserves custom dimensions and margins', async t => {
    const page = { width: 801.05, height: 612.15, top: 40.55, right: 22.95, bottom: 50.35, left: 0 };
    const word = await openWord(t, { page: { ...page, headerDistance: 24 }, respond: ({ pageSetup }, revision) =>
        ({ layout: { ...revision.layout, page: pageSetup }, history: 'page-proof' }) });
    const { byId, document, editor, window, requests } = word;
    const button = byId('word-page-setup');
    const dialog = byId('object-dialog');
    button.getBoundingClientRect = () => new window.DOMRect(170, 730, 110, 32);
    dialog.getBoundingClientRect = () => new window.DOMRect(0, 0, 360, 400);
    button.click();
    assert.ok(dialog.matches('dialog[data-editor-panel][open]'));
    assert.equal(dialog.style.left, '170px');
    assert.equal(dialog.style.top, '325px');
    assert.equal(byId('word-page-size').value, 'custom');
    assert.equal(byId('word-page-orientation').value, 'landscape');
    assert.equal(byId('word-page-margins').value, 'custom');
    for (const [field, value] of Object.entries(page)) assert.equal(byId('word-page-' + field).value, String(value));
    assert.equal(byId('object-apply').disabled, true);
    word.input('word-page-orientation', 'portrait');
    editor.focus();
    assert.equal(document.activeElement, editor);
    assert.equal(dialog.open, true);
    assert.equal(byId('word-insert-table').disabled, true);
    await word.submit();
    assert.deepEqual(requests, [{ version: 'v1', token: 'token-1',
        pageSetup: { ...page, width: page.height, height: page.width } }]);
    assert.equal(document.documentElement.style.getPropertyValue('--page-width'), '612.15pt');
    assert.equal(dialog.open, false);
    assert.equal(document.activeElement, editor);
    word.click('word-insert-table');
    assert.equal(byId('word-page-fields').hidden, true);
    assert.equal(button.disabled, true);
});

test('Page setup checks column width and saves only the requested layout changes', async t => {
    const dimensions = { width: 360, height: 612, top: 72, right: 72, bottom: 72, left: 72 };
    const page = { ...dimensions, columns: 1, columnGap: 36 };
    const word = await openWord(t, { page, respond: ({ pageSetup }, revision) => ({
        layout: { ...revision.layout, page: { ...revision.layout.page, ...pageSetup } },
    }) });
    const { byId, requests } = word;
    word.click('word-page-setup');
    const gap = byId('word-page-column-gap');
    assert.ok(gap.readOnly);
    word.input('word-page-columns', '3');
    assert.equal(gap.readOnly, false);
    word.input(gap.id, '60');
    await word.submit();
    assert.equal(requests.length, 0);
    assert.equal(word.document.activeElement, gap);
    word.input(gap.id, '18.5');
    await word.submit();
    assert.deepEqual(requests[0].pageSetup, { ...dimensions, columns: 3, columnGap: 18.5 });
    word.click('word-page-setup');
    assert.equal(byId('word-page-columns').value, '3');
    assert.equal(gap.value, '18.5');
    word.input('word-page-columns', '1');
    await word.submit();
    assert.deepEqual(requests[1].pageSetup, { ...dimensions, columns: 1 });
});

test('Page setup submits only changed header or footer text and preserves fields it cannot edit', async t => {
    const dimensions = { width: 612, height: 792, top: 72, right: 72, bottom: 72, left: 72 };
    const word = await openWord(t, { page: { ...dimensions, headerText: '', footerText: 'Confidential' },
        respond: ({ pageSetup }, revision) => ({ layout: { ...revision.layout,
            page: { ...revision.layout.page, ...pageSetup, footerText: null } } }) });
    const { byId, requests } = word;
    word.click('word-page-setup');
    assert.equal(byId('word-page-footer').value, 'Confidential');
    assert.equal(byId('object-apply').disabled, true);
    word.input('word-page-header', 'Quarterly update');
    await word.submit();
    assert.deepEqual(requests[0].pageSetup, { ...dimensions, headerText: 'Quarterly update' });
    word.click('word-page-setup');
    assert.equal(byId('word-page-footer').parentElement.hidden, true);
    assert.equal(byId('word-page-header').value, 'Quarterly update');
    word.input('word-page-header', 'First\u2028Second');
    await word.submit();
    assert.equal(requests.length, 1);
    assert.equal(word.document.activeElement.id, 'word-page-header');
    word.input('word-page-header', '');
    await word.submit();
    assert.deepEqual(requests[1].pageSetup, { ...dimensions, headerText: '' });
});

test('Page setup edits a numbered footer label, distances and first page with undo', async t => {
    const dimensions = { width: 612, height: 792, top: 72, right: 72, bottom: 72, left: 72 };
    const page = { ...dimensions, headerDistance: 24, footerDistance: 36, differentFirstPage: false,
        headerText: null, footerText: 'Depot', footerPageNumbering: 'page',
        footer: [{ text: 'Depot\tPage \f', align: 'left' }], firstHeader: [], firstFooter: [] };
    const word = await openWord(t, { page, respond(body, revision) {
        return { history: 'proof-' + revision.version, layout: { ...revision.layout,
            page: body.restore ? page : { ...page, ...body.pageSetup } } };
    } });
    const { document, byId, requests } = word;
    word.click('word-edit-footerPageNumbering');
    assert.equal(document.activeElement, byId('word-page-footer-numbering'));
    assert.equal(document.activeElement.value, 'page');
    assert.equal(byId('word-page-footer').value, 'Depot');
    assert.equal(byId('word-page-header').disabled, true);
    assert.equal(byId('word-page-header-distance').value, '24');
    assert.equal(byId('object-apply').disabled, true);
    word.input('word-page-footer', 'Updated');
    word.input('word-page-footer-numbering', 'pageOfTotal');
    word.input('word-page-header-distance', '316.85');
    word.input('word-page-footer-distance', '0');
    word.click('word-page-different-first');
    assert.equal(byId('word-page-first-help').hidden, false);
    await word.submit();
    assert.equal(requests.length, 0);
    assert.equal(document.activeElement, byId('word-page-header-distance'));
    word.input('word-page-header-distance', '25.05');
    await word.submit();
    assert.deepEqual(requests[0].pageSetup, { ...dimensions, footerText: 'Updated', footerPageNumbering: 'pageOfTotal',
        headerDistance: 25.05, footerDistance: 0, differentFirstPage: true });
    assert.equal(document.documentElement.style.getPropertyValue('--page-footer'), '0pt');
    word.click('undo');
    await setImmediate();
    assert.equal(requests[1].restore, 'proof-v1');
    assert.equal(document.documentElement.style.getPropertyValue('--page-header'), '24pt');
    word.click('word-page-setup');
    assert.equal(byId('word-page-different-first').checked, false);
    assert.equal(byId('word-page-footer-numbering').value, 'page');
});

function editPageStory({ window, document, byId }, kind, pageIndex = 0) {
    const region = document.querySelectorAll('.word-' + kind)[pageIndex];
    region.dispatchEvent(new window.MouseEvent('dblclick', { bubbles: true }));
    assert.equal(byId('object-dialog').open, false);
    return region.querySelector('input');
}

function storyKey({ window, document }, key) {
    document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
}

const storyDimensions = { width: 595.3, height: 841.9, top: 54, right: 52.9, bottom: 51.5, left: 52.9 };

test('Undo and Redo of saved headers keep the focused outline button and body nodes', async t => {
    const header = text => ({ header: [{ text, align: 'left' }], headerText: text });
    const page = { ...storyDimensions, headerDistance: 24, ...header('Original') };
    const revisions = new Map();
    const word = await openWord(t, {
        content: {
            mergeScope: 'same-document-generation',
            paragraphs: [{ ...paragraph(0, 'Heading'), style: 'heading1' }, paragraph(1, 'Locked', true)],
            layout: { page, blocks: [{}, {}], styles: [] },
        },
        respond({ pageSetup, restore }, revision) {
            const history = revision.version;
            revisions.set(history, revision);
            if (restore) return { ...revisions.get(restore), history };
            return { history, layout: { ...revision.layout, page: { ...page, ...header(pageSetup.headerText) } } };
        },
    });
    const { editor, byId, document, window, requests } = word;
    for (const text of ['First edit', 'Second edit']) {
        const input = editPageStory(word, 'header');
        word.input(input.id, text);
        storyKey(word, 'Enter');
        await setImmediate();
    }
    const heading = byId('outline-items').querySelector('button');
    const body = [...editor.children];
    heading.focus();
    for (const [shiftKey, text] of [[false, 'First edit'], [false, 'Original'], [true, 'First edit'], [true, 'Second edit']]) {
        const event = new window.KeyboardEvent('keydown', { key: 'z', ctrlKey: true, shiftKey, bubbles: true, cancelable: true });
        document.activeElement.dispatchEvent(event);
        assert.ok(event.defaultPrevented);
        await setImmediate();
        assert.equal(document.activeElement, heading);
        for (const [index, node] of body.entries()) assert.equal(editor.children[index], node);
        assert.equal(document.querySelector('.word-header').textContent, text);
    }
    assert.deepEqual(requests.map(request => request.restore), [undefined, undefined, 'v2', 'v1', 'v4', 'v3']);
});

test('A shared numbered footer edits only its label in place and preserves the page fields', async t => {
    const footer = [{ text: 'Project delivery\tPage \f of \v', align: 'left', paragraph: { bold: true } }];
    const word = await openWord(t, { page: { ...storyDimensions, headerDistance: 23.05, footerDistance: 24.45,
        differentFirstPage: true, header: [{ text: 'Depot', align: 'left' }], headerText: 'Depot', firstHeader: [],
        footer, firstFooter: footer, firstFooterShared: true, footerText: 'Project delivery', footerPageNumbering: 'pageOfTotal' } });
    const { document, byId } = word;
    assert.equal(editPageStory(word, 'header'), null);
    const input = editPageStory(word, 'footer');
    assert.equal(document.activeElement, input);
    assert.equal(input.value, 'Project delivery');
    assert.equal(input.parentElement.style.fontWeight, '700');
    assert.equal(input.nextElementSibling.textContent, 'Page 1 of 1');
    assert.match(byId('word-story-status').textContent, /All pages/);
    word.input(input.id, 'Project handover');
    storyKey(word, 'Enter');
    input.blur();
    await setImmediate();
    assert.equal(word.requests.length, 1);
    assert.deepEqual(word.requests[0].pageSetup, { ...storyDimensions, footerText: 'Project handover' });
    assert.equal(input.isConnected, false);
    assert.equal(byId('word-story-status').textContent, '');
});

test('Independent headers with identical text use distinct fields on the first and later pages', async t => {
    const header = [{ text: 'Depot', align: 'right' }];
    const page = { ...storyDimensions, differentFirstPage: true, firstHeader: header, header,
        firstHeaderText: 'Depot', headerText: 'Depot', firstHeaderShared: false };
    const word = await openWord(t, { content: { paragraphs: [paragraph(0, 'First'), paragraph(1, 'Last')],
        layout: { page, blocks: [{}, { paragraph: { breakBefore: true } }] } } });
    const first = editPageStory(word, 'header');
    assert.match(first.getAttribute('aria-label'), /First page/);
    assert.equal(first.parentElement.style.textAlign, 'right');
    word.input(first.id, '');
    first.blur();
    await setImmediate();
    assert.deepEqual(word.requests[0].pageSetup, { ...storyDimensions, firstHeaderText: '' });
    const later = editPageStory(word, 'header', 1);
    assert.match(later.getAttribute('aria-label'), /From page 2/);
    word.input(later.id, 'Station');
    storyKey(word, 'Enter');
    await setImmediate();
    assert.deepEqual(word.requests[1].pageSetup, { ...storyDimensions, headerText: 'Station' });
});

test('An empty first footer supports cancellation, validation and saving without a default story', async t => {
    const word = await openWord(t, { page: { ...storyDimensions, differentFirstPage: true, footerDistance: 36,
        firstFooter: [], firstFooterText: '', footerPageNumbering: null, footerText: null } });
    const { document, byId } = word;
    assert.equal(byId('word-edit-footerPageNumbering').disabled, true);
    const first = editPageStory(word, 'footer');
    assert.equal(first.value, '');
    word.input(first.id, 'Draft');
    assert.equal(byId('save-status').textContent, 'Draft');
    storyKey(word, 'Escape');
    assert.equal(document.querySelector('.word-footer').childElementCount, 0);
    const input = editPageStory(word, 'footer');
    word.input(input.id, 'Cover\u2028text');
    storyKey(word, 'Enter');
    assert.match(byId('notice-text').textContent, /single line/);
    assert.equal(word.requests.length, 0);
    word.input(input.id, 'Cover');
    storyKey(word, 'Enter');
    await setImmediate();
    assert.deepEqual(word.requests[0].pageSetup, { ...storyDimensions, firstFooterText: 'Cover' });
    word.click('word-page-setup');
    assert.equal(byId('word-page-footer-numbering').parentElement.hidden, true);
    word.click('word-page-different-first');
    await word.submit();
    assert.deepEqual(word.requests[1].pageSetup, { ...storyDimensions, differentFirstPage: false });
});

test('Inline header commits flush body typing and recheck sharing and write access', async t => {
    for (const change of [{}, { canWrite: false }, { firstHeaderShared: false }]) {
        const page = { ...storyDimensions, differentFirstPage: true, firstHeaderShared: true, headerText: '' };
        const word = await openWord(t, { page, respond({ paragraphs }, revision) {
            if (paragraphs) return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })),
                history: 'proof', canWrite: change.canWrite, layout: { ...revision.layout, page: { ...page, ...change },
                    blocks: paragraphs.map(item => revision.layout.blocks[item.source] ?? {}) } };
        } });
        await insertParagraph(word);
        const input = editPageStory(word, 'header');
        word.input(input.id, 'New title');
        storyKey(word, 'Enter');
        await setImmediate();
        assert.ok(word.requests[0].paragraphs);
        if (!Object.keys(change).length) {
            assert.deepEqual(word.requests[1], { token: 'token-2', version: 'v2', history: 'proof',
                pageSetup: { ...storyDimensions, headerText: 'New title' } });
        } else {
            assert.equal(word.requests.length, 1);
            assert.equal(input.readOnly, true);
            assert.match(word.byId('notice-text').textContent, /no longer available/);
            storyKey(word, 'Escape');
            assert.equal(input.isConnected, false);
        }
    }
});

test('Conflicting first header edits remain available in recovery without opening Page setup', async t => {
    const word = await openWord(t, { page: { ...storyDimensions, differentFirstPage: true,
        firstHeaderText: 'Original', headerText: 'Default' }, respond: () => new Response(null, { status: 409 }) });
    const input = editPageStory(word, 'header');
    word.input(input.id, 'Changed');
    input.blur();
    await setImmediate();
    assert.equal(word.byId('object-dialog').open, false);
    assert.equal(input.readOnly, true);
    const button = word.document.querySelector('.editor-recovery-action button');
    assert.equal(button.parentElement.hidden, false);
    button.click();
    const [local, original] = word.byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Header · First page: Changed/);
    assert.match(original.value, /Header · First page: Original/);
    assert.equal(word.requests.length, 1);
});

test('A blank header survives repagination and can retry a locked save without another prompt', async t => {
    let locked = true;
    const word = await openWord(t, { page: { ...storyDimensions, headerText: '' },
        respond: () => locked ? new Response(null, { status: 423 }) : {} });
    const { document, byId, window } = word;
    const frame = document.querySelector('.word-page-frame');
    const replacement = frame.cloneNode(true);
    const input = editPageStory(word, 'header');
    word.input(input.id, 'Retry this');
    frame.replaceWith(replacement);
    byId('editor').dispatchEvent(new window.Event('word-pagination'));
    assert.equal(replacement.querySelector('.word-header input'), input);
    assert.equal(document.activeElement, input);
    input.blur();
    await setImmediate();
    assert.equal(byId('object-dialog').open, false);
    assert.match(byId('notice-text').textContent, /locked/);
    assert.equal(input.value, 'Retry this');
    assert.equal(document.activeElement, input);
    locked = false;
    storyKey(word, 'Enter');
    await setImmediate();
    assert.equal(word.requests.length, 2);
    assert.deepEqual(word.requests[1].pageSetup, { ...storyDimensions, headerText: 'Retry this' });
    assert.equal(input.isConnected, false);
});

test('Page setup flushes typing first and uses the resulting version and history for Apply, Undo and Redo', async t => {
    const page = { width: 612, height: 792, top: 72, right: 72, bottom: 72, left: 72 };
    const updated = { width: 841.9, height: 595.3, top: 36, right: 36, bottom: 36, left: 36.05 };
    const word = await openWord(t, { page, respond(body, revision) {
        const history = 'proof-' + revision.version;
        if (body.paragraphs) return { history,
            paragraphs: body.paragraphs.map((item, source) => ({ ...item, source })),
            layout: { ...revision.layout, blocks: body.paragraphs.map(item => revision.layout.blocks[item.source] ?? {}) } };
        return { history, layout: { ...revision.layout, page: body.restore === 'proof-v2' ? page : updated } };
    } });
    const { byId, requests, document } = word;
    await insertParagraph(word);
    word.click('word-page-setup');
    assert.equal(byId('word-page-size').value, 'letter');
    assert.equal(byId('word-page-margins').value, 'normal');
    word.input('word-page-orientation', 'landscape');
    word.input('word-page-size', 'a4');
    word.input('word-page-margins', 'narrow');
    word.input('word-page-left', '36.05');
    assert.equal(byId('word-page-margins').value, 'custom');
    await word.submit();
    assert.equal(requests.length, 2, byId('object-error').textContent);
    assert.ok(requests[0].paragraphs);
    assert.deepEqual(requests[1], { version: 'v2', token: 'token-2', history: 'proof-v1', pageSetup: updated });
    word.click('undo');
    await setImmediate();
    assert.deepEqual(requests[2], { version: 'v3', token: 'token-3', history: 'proof-v2', restore: 'proof-v2' });
    assert.equal(document.documentElement.style.getPropertyValue('--page-width'), '612pt');
    word.click('redo');
    await setImmediate();
    assert.deepEqual(requests[3], { version: 'v4', token: 'token-4', history: 'proof-v3', restore: 'proof-v3' });
    assert.equal(document.documentElement.style.getPropertyValue('--page-width'), '841.9pt');
});

test('Page setup validates dimensions and margins against the selected axes before posting', async t => {
    const word = await openWord(t);
    word.click('word-page-setup');
    for (const [field, invalid, valid] of [
        ['width', '143.95', '144'], ['height', '1584.05', '1584'], ['top', '633.65', '633.6'],
        ['bottom', '-1', '0'], ['left', '57.65', '57.6'], ['right', '', '0'],
    ]) {
        const id = 'word-page-' + field;
        word.input(id, invalid);
        await word.submit();
        assert.equal(word.requests.length, 0);
        assert.equal(word.document.activeElement.id, id);
        word.input(id, valid);
    }
    await word.submit();
    assert.deepEqual(word.requests[0].pageSetup, { width: 144, height: 1584, top: 633.6, bottom: 0, left: 57.6, right: 0 });
});

test('Page setup requires permission and a supported page, including after a pending save', async t => {
    for (const options of [{ canEdit: false }, { canEditPageSetup: false }, { page: { width: 600 } }]) {
        const word = await openWord(t, options);
        assert.equal(word.byId('word-page-setup').disabled, true);
    }
    const word = await openWord(t, { respond: ({ paragraphs }) => ({
        canEditPageSetup: false, paragraphs: paragraphs.map((item, source) => ({ ...item, source })),
    }) });
    const { byId, requests } = word;
    await insertParagraph(word);
    word.click('word-page-setup');
    word.input('word-page-margins', 'wide');
    await word.submit();
    assert.equal(requests.length, 1);
    assert.ok(requests[0].paragraphs);
    assert.match(byId('object-error').textContent, /no longer available/);
    assert.equal(byId('object-apply').disabled, true);
    word.click('object-cancel');
    assert.equal(byId('word-page-setup').disabled, true);
});

test('a failed text save keeps both drafts in recovery and prevents the Page setup request', async t => {
    const word = await openWord(t, { respond: () => Response.json({ error: 'Conflict' }, { status: 409 }) });
    const { requests, byId } = word;
    await insertParagraph(word);
    word.click('word-page-setup');
    word.input('word-page-size', 'a4');
    await word.submit();
    assert.equal(requests.length, 1);
    assert.ok(requests[0].paragraphs);
    assert.equal(byId('object-apply').disabled, true);
    const local = reviewLocalObjectEdits(word).querySelector('textarea').value;
    assert.match(local, /Paragraph/);
    assert.match(local, /Page setup.*width: 595\.3.*height: 841\.9/s);
});

test('Page setup conflicts keep the local and original settings available for recovery', async t => {
    const word = await openWord(t, { respond: () => new Response(null, { status: 409 }) });
    word.click('word-page-setup');
    word.input('word-page-size', 'letter');
    word.input('word-page-margins', 'wide');
    await word.submit();
    assert.equal(word.byId('object-apply').disabled, true);
    const [local, original] = reviewLocalObjectEdits(word).querySelectorAll('textarea');
    assert.match(local.value, /Page setup.*width: 612.*right: 144/s);
    assert.match(original.value, /Page setup.*width: 600.*right: 50/s);
    assert.equal(word.requests.length, 1);
});

test('table separator drags respect zoom, cancel cleanly and save a single undoable edit', async t => {
    const word = await openWord(t, { respond: () => ({ history: 'resize-proof' }) });
    const { editor, window, document, byId, requests } = word;
    const text = editor.querySelector('[data-table-paragraph="2"]');
    const target = text.closest('td');
    target.getBoundingClientRect = () => new window.DOMRect(10, 20, 192, 80);
    target.setPointerCapture = id => assert.equal(id, 1);
    Object.defineProperty(target, 'currentCSSZoom', { value: 2 });
    const pointer = (...args) => tablePointer(word, text, ...args);
    assert.equal(pointer('pointerdown', 80, 60), false);
    assert.equal(pointer('pointerdown', 201, 60), true);
    pointer('pointermove', 241, 60);
    assert.ok(document.querySelector('.word-resize-guide'));
    pointer('pointercancel', 241, 60);
    assert.equal(document.querySelector('.word-resize-guide'), null);
    pointer('pointerdown', 80, 99);
    document.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Escape' }));
    pointer('pointerup', 80, 140);
    assert.equal(requests.length, 0);
    pointer('pointerdown', 201, 60);
    pointer('pointerup', 241, 60);
    await setImmediate();
    assert.deepEqual(requests, [{ version: 'v1', token: 'token-1',
        tableEdit: { source: 1, kind: 'columnWidth', row: 1, column: 2, size: 87 } }]);
    assert.equal(byId('object-dialog').open, false);
    word.click('undo');
    await setImmediate();
    assert.equal(requests[1].restore, 'resize-proof');
});

async function zoomedTable(t, columns, column, limit, nested = false) {
    const total = columns.reduce((sum, width) => sum + width, 0);
    const layout = { columns, fixedLayout: true, width: { unit: 'twips', value: total },
        canEditStructure: true, tableIndex: nested ? 1 : 0,
        rows: [{ cells: columns.map((_, i) => cell('Column ' + i, i + 1)) }] };
    const outer = { ...cell('Outer', 0), padding: { left: 150, right: 150 },
        nestedTables: [{ beforeParagraph: 1, table: layout }] };
    const word = await openWord(t, { initialTable: nested ? { columns: [12000], rows: [{ cells: [outer] }] } : layout });
    const { editor, window, document } = word;
    document.documentElement.style.setProperty('--zoom', '1.5');
    const target = editor.querySelector(`[data-table-paragraph="${column + 1}"]`).closest('td');
    const grid = target.closest('table');
    // At 150% zoom ten twips occupy one displayed pixel.
    const width = Math.min(limit, total / 10);
    const left = 60 + width * columns.slice(0, column).reduce((sum, value) => sum + value, 0) / total;
    if (nested) {
        // jsdom retains point values in computed styles. Model the browser's CSS pixels.
        grid.parentElement.style.padding = '0 10px';
        Object.defineProperty(grid.parentElement, 'clientWidth', { value: limit / 1.5 + 20 });
    } else grid.parentElement.getBoundingClientRect = () => new window.DOMRect(60, 0, limit, 40);
    grid.getBoundingClientRect = () => new window.DOMRect(60, 0, width, 40);
    target.getBoundingClientRect = () => new window.DOMRect(left, 0, width * columns[column] / total, 40);
    target.setPointerCapture = () => {};
    return { word, target, x: target.getBoundingClientRect().right - 1 };
}

test('drag saves the requested divider position as the table enters and leaves its width limit', async t => {
    for (const [columns, column, limit, delta, expected, nested] of [
        [[6000, 6000], 0, 900, 30, 6857],
        [[3000, 3000, 6000], 1, 900, 30, 3857],
        [[3000, 3000, 3000], 1, 1200, 30, 3300],
        [[3000, 3000, 3000], 1, 930, 60, 4333, true],
        [[3000, 4000, 3000], 1, 900, -60, 2700],
    ]) {
        const { word, target, x } = await zoomedTable(t, columns, column, limit, nested);
        assert.ok(tablePointer(word, target, 'pointerdown', x, 20));
        tablePointer(word, target, 'pointerup', x + delta, 20);
        await setImmediate();
        assert.deepEqual(word.requests.map(request => request.tableEdit), [
            { kind: 'columnWidth', source: 1, row: 0, column, size: expected / 20, ...(nested && { tableIndex: 1 }) },
        ]);
    }
});

test('nested AutoFit targets the measured column width within the parent cell padding', async t => {
    const { word, target, x } = await zoomedTable(t, [3000, 3000, 6000], 1, 900, true);
    const { window } = word;
    window.HTMLTableCellElement.prototype.getBoundingClientRect = function () {
        assert.ok(this.closest('.word-fit-measure'));
        return new window.DOMRect(0, 0, 200, 40);
    };
    assert.ok(tablePointer(word, target, 'dblclick', x, 20));
    await setImmediate();
    // 4500 of 13500 twips receives 200 of the available 600 unzoomed pixels.
    assert.deepEqual(word.requests[0].tableEdit,
        { kind: 'columnWidth', source: 1, tableIndex: 1, row: 0, column: 1, size: 225 });
});

test('double-click fits the widest unwrapped cell and the keyboard menu fits a wrapped row', async t => {
    const word = await openWord(t);
    const { editor, window, document, byId, requests } = word;
    // jsdom has no layout. Model two rows with different intrinsic widths.
    window.HTMLTableCellElement.prototype.getBoundingClientRect = function () {
        if (!this.closest('.word-fit-measure')) return new window.DOMRect(10, 20, 144, 60);
        if (this.style.width === 'max-content') return new window.DOMRect(0, 0, this.dataset.row === '1' ? 120 : 40, 20);
        assert.equal(this.style.width, '96px');
        return new window.DOMRect(0, 0, 96, 36);
    };
    document.documentElement.style.setProperty('--zoom', '1.5');
    const text = editor.querySelector('[data-table-paragraph="1"]');
    text.closest('td').setPointerCapture = () => {};
    for (let i = 0; i < 2; i++) {
        for (const type of ['pointerdown', 'pointerup', 'click']) tablePointer(word, text, type, 153, 40);
    }
    assert.equal(byId('word-cell-edit').hidden, true);
    assert.equal(requests.length, 0);
    assert.ok(tablePointer(word, text, 'dblclick', 153, 40));
    await setImmediate();
    assert.deepEqual(requests[0].tableEdit, { kind: 'columnWidth', source: 1, row: 0, column: 2, size: 90 });
    const bottom = editor.querySelector('[data-table-paragraph="2"]');
    bottom.focus();
    bottom.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'F10', shiftKey: true, bubbles: true, cancelable: true }));
    menuItem(word, 'AutoFit row').click();
    await setImmediate();
    assert.deepEqual(requests[1].tableEdit, { kind: 'rowHeight', source: 1, row: 1, column: 2, size: 27 });
    assert.equal(document.querySelector('.word-fit-measure'), null);
    assert.equal(byId('object-dialog').open, false);
    const normal = editor.querySelector('[data-table-paragraph="1"]');
    tablePointer(word, normal, 'click', 60, 40);
    assert.equal(byId('word-cell-text').value, 'Top right');
});

test('the far side of an internal separator resizes the preceding column or header row', async t => {
    const word = await openWord(t, { initialTable: { columns: [1200, 1200], rows: [
        { header: true, cells: [cell('A', 0), cell('B', 1)] },
        { cells: [cell('C', 2), cell('D', 3)] },
    ] } });
    const { editor, window, requests } = word;
    window.HTMLTableCellElement.prototype.getBoundingClientRect = function () {
        return new window.DOMRect(Number(this.dataset.column) * 80, Number(this.dataset.row) * 40, 80, 40);
    };
    let captured;
    window.HTMLTableCellElement.prototype.setPointerCapture = function () { captured = this; };
    for (const [x, y, endX, endY] of [[81, 60, 101, 60], [120, 41, 120, 61]]) {
        const target = editor.querySelector('[data-table-paragraph="3"]');
        assert.ok(tablePointer(word, target, 'pointerdown', x, y));
        assert.equal(captured, target.closest('td'));
        tablePointer(word, target, 'pointerup', endX, endY);
        await setImmediate();
    }
    assert.deepEqual(requests.map(request => request.tableEdit), [
        { kind: 'columnWidth', row: 1, column: 0, source: 1, size: 75 },
        { kind: 'rowHeight', row: 0, column: 1, source: 1, size: 45 },
    ]);
});

test('a failed text flush before AutoFit leaves the document draft and recovery controls available', async t => {
    const word = await openWord(t, { respond: () => Response.json({ error: 'Conflict' }, { status: 409 }) });
    const { editor, window, requests, byId } = word;
    editor.focus();
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    await setImmediate();
    window.HTMLTableCellElement.prototype.getBoundingClientRect = () => new window.DOMRect(0, 0, 100, 40);
    const target = editor.querySelector('[data-table-paragraph="1"]');
    assert.ok(tablePointer(word, target, 'dblclick', 99, 20));
    await setImmediate();
    assert.equal(requests.length, 1);
    assert.ok(requests[0].paragraphs);
    assert.equal(byId('save-status').textContent, 'Reload required');
    assert.match(byId('notice-text').textContent, /Copy your edits/);
    assert.equal(byId('object-dialog').open, false);
});

test('nested row separator targets only the inner table and blocks further writes after conflict', async t => {
    const outer = cell('Outer', 0);
    outer.nestedTables = [{ beforeParagraph: 1, table: { tableIndex: 1, canEditStructure: true,
        columns: [1200], rows: [{ cells: [cell('Inner', 1)] }] } }];
    const word = await openWord(t, { initialTable: { columns: [2400], rows: [{ cells: [outer] }] },
        respond: () => Response.json({ error: 'Changed' }, { status: 409 }) });
    const { editor, window, requests, byId } = word;
    window.HTMLTableCellElement.prototype.getBoundingClientRect = function () {
        return new window.DOMRect(0, 0, 80, this.dataset.tableIndex === '1' ? 40 : 100);
    };
    const inner = editor.querySelector('[data-table-paragraph="1"]');
    assert.ok(tablePointer(word, inner, 'dblclick', 40, 39));
    await setImmediate();
    assert.deepEqual(requests[0].tableEdit, { kind: 'rowHeight', source: 1, tableIndex: 1, row: 0, column: 0, size: 30 });
    assert.equal(byId('object-dialog').open, false);
    assert.equal(byId('save-status').textContent, 'Reload required');
    tablePointer(word, inner, 'dblclick', 40, 39);
    assert.equal(requests.length, 1);
});

test('read-only, protected and spanning cells ignore resize gestures', async t => {
    for (const options of [{ canEdit: false }, { canEditStructure: false }, {}]) {
        const word = await openWord(t, options);
        const target = word.editor.querySelector('td');
        target.getBoundingClientRect = () => new word.window.DOMRect(0, 0, 100, 50);
        for (const type of ['pointerdown', 'dblclick']) {
            assert.equal(tablePointer(word, target, type, 99, 20), false);
            assert.equal(tablePointer(word, target, type, 30, 49), false);
        }
        assert.equal(word.requests.length, 0);
    }
});

test('after Enter, table insertion flushes both paragraphs and places the table before the second', async t => {
    const word = await openWord(t, { respond(body, revision) {
        if (body.paragraphs) {
            const { paragraphs } = body;
            const blocks = paragraphs.map(({ source }) => revision.layout.blocks[source] ?? {});
            return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { ...revision.layout, blocks } };
        }
        return {
            paragraphs: [
                revision.paragraphs[0],
                paragraph(1, 'Inserted table', true),
                ...revision.paragraphs.slice(1).map(item => ({ ...item, source: item.source + 1 })),
            ],
            layout: { ...revision.layout, blocks: [{}, { table }, {}, { table }, {}] },
        };
    } });
    const { editor, window, document, requests } = word;
    editor.focus();
    const walker = document.createTreeWalker(editor, window.NodeFilter.SHOW_TEXT);
    while (walker.nextNode() && walker.currentNode.data !== 'First') {}
    const first = walker.currentNode;
    document.getSelection().setBaseAndExtent(first, 2, first, 2);
    document.dispatchEvent(new window.Event('selectionchange'));
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    await setImmediate();
    assert.equal(word.byId('save-status').dataset.state, 'dirty');
    word.click('word-insert-table');
    assert.equal(word.byId('save-status').textContent, 'Unsaved changes');
    assert.ok(word.byId('word-table-grid').matches('.editor-table-size[data-table-picker]'));
    word.input('word-table-rows', '2');
    word.input('word-table-columns', '4');
    assert.equal(word.byId('save-status').textContent, 'Draft');
    await word.submit();
    assert.equal(requests.length, 2, word.byId('object-error').textContent);
    assert.deepEqual(requests[0].paragraphs.slice(0, 2).map(p => p.runs.map(r => r.text).join('')), ['Fi', 'rst']);
    assert.deepEqual(requests[1], { version: 'v2', token: 'token-2',
        tableEdit: { kind: 'insert', source: 1, offset: 0, rows: 2, columns: 4 } });
    assert.equal(word.byId('object-dialog').open, false);
    assert.match(editor.textContent, /^FiMerged.*rst/);
    assert.equal(document.activeElement.closest('table'), editor.querySelector('table'));
    assert.equal(editor.querySelectorAll('.word-table').length, 2);
});

test('picture insertion pins the cursor within the paragraph and rejects a moved insertion point', async t => {
    let decode;
    const word = await openWord(t, { decodeImage(image) { decode = image.onload; } });
    const { editor, window, document, byId, requests } = word;
    const cursor = offset => {
        editor.focus();
        const text = document.createTreeWalker(editor.querySelector('p'), window.NodeFilter.SHOW_TEXT).nextNode();
        document.getSelection().setBaseAndExtent(text, offset, text, offset);
        document.dispatchEvent(new window.Event('selectionchange'));
    };
    cursor(2);
    word.click('word-insert-picture');
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    for (let attempt = 0; attempt < 8 && !decode; attempt++) await setImmediate();
    cursor(3);
    decode();
    await setImmediate();
    assert.equal(byId('object-dialog').open, true);
    assert.match(byId('object-error').textContent, /insertion point changed/);
    assert.equal(requests.length, 0);
    cursor(2);
    await word.submit();
    assert.equal(requests.length, 1);
    assert.equal(requests[0].pictureInsert.source, 0);
    assert.equal(requests[0].pictureInsert.offset, 2);
});

test('table layout posts logical cells and insertion boundaries across merged cells', async t => {
    const word = await openWord(t);
    const actions = [
        [1, 2, 'rowAfter', {}, { kind: 'insertRow', row: 2, column: 2 }],
        [1, 2, 'rowBefore', {}, { kind: 'insertRow', row: 1, column: 2 }],
        [0, 0, 'columnAfter', {}, { kind: 'insertColumn', row: 0, column: 2 }],
        [1, 2, 'columnBefore', {}, { kind: 'insertColumn', row: 1, column: 2 }],
        [1, 2, 'columnAfter', {}, { kind: 'insertColumn', row: 1, column: 3 }],
        [1, 2, 'deleteRow', {}, { kind: 'deleteRow', row: 1, column: 2 }],
        [1, 2, 'deleteColumn', {}, { kind: 'deleteColumn', row: 1, column: 2 }],
        [0, 2, 'merge', {}, { kind: 'merge', row: 0, column: 2, rows: 2, columns: 1 }],
        [0, 0, 'split', {}, { kind: 'split', row: 0, column: 0 }],
        [1, 2, 'rowHeight', { size: '40.5' }, { kind: 'rowHeight', row: 1, column: 2, size: 40.5 }],
        [1, 2, 'columnWidth', { size: '85' }, { kind: 'columnWidth', row: 1, column: 2, size: 85 }],
        [1, 2, 'fill', { color: '#bada55' }, { kind: 'fill', row: 1, column: 2, color: '#BADA55' }],
        [1, 2, 'border', { color: '#123abc' }, { kind: 'border', row: 1, column: 2, color: '#123ABC' }],
        [1, 2, 'deleteTable', {}, { kind: 'deleteTable', row: 1, column: 2 }],
    ];
    for (const [index, [row, column, action, fields, expected]] of actions.entries()) {
        word.selectCell(row, column);
        word.click('word-table-layout');
        assert.equal(word.byId('word-table-context').textContent, `Row ${row + 1}, column ${column + 1}`);
        tableAction(word, action).click();
        if (['insertRow', 'insertColumn', 'deleteRow', 'deleteColumn', 'split'].includes(expected.kind)) {
            assert.equal(word.byId('object-dialog').open, false, action);
            await setImmediate();
        } else {
            assert.equal(word.byId('object-dialog').open, true, action);
            assert.equal(word.byId('save-status').dataset.state, 'saved', action);
            assert.equal(word.byId('word-table-grid').hasAttribute('data-table-picker'), false, action);
            if (action === 'deleteTable') assert.match(word.byId('word-table-action-help').textContent, /all its contents/);
            if (action === 'rowHeight') assert.equal(word.byId('word-table-size').value, '30');
            for (const [field, value] of Object.entries(fields)) word.input(`word-table-${field}`, value);
            if (Object.keys(fields).length) assert.equal(word.byId('save-status').textContent, 'Draft', action);
            await word.submit();
        }
        assert.deepEqual(word.requests[index], {
            version: `v${index + 1}`, token: `token-${index + 1}`, tableEdit: { ...expected, source: 1 },
        }, action);
    }
});

test('a direct table action refuses a changed layout after flushing paragraph edits', async t => {
    const word = await openWord(t, { respond({ paragraphs }, revision) {
        const blocks = paragraphs.map(item => revision.layout.blocks[item.source] ?? {});
        blocks.find(block => block.table).table.columns[0] += 100;
        return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { ...revision.layout, blocks } };
    } });
    await insertParagraph(word);
    rightClick(word, word.selectCell(0, 0));
    menuItem(word, 'Split merged cell').click();
    await setImmediate();
    assert.equal(word.requests.length, 1);
    assert.ok(word.requests[0].paragraphs);
    assert.equal(word.byId('object-dialog').open, true);
    assert.equal(word.byId('object-apply').disabled, true);
    assert.match(word.byId('object-error').textContent, /table changed/);
});

test('a direct deletion can be undone and a deletion without Undo requires confirmation', async t => {
    const word = await openWord(t, { respond: () => ({ history: 'proof' }) });
    const target = word.selectCell(1, 2);
    rightClick(word, target);
    menuItem(word, 'Delete column').click();
    assert.equal(word.byId('object-dialog').open, false);
    await setImmediate();
    assert.deepEqual(word.requests[0].tableEdit, { kind: 'deleteColumn', row: 1, column: 2, source: 1 });
    word.click('undo');
    await setImmediate();
    assert.equal(word.requests[1].restore, 'proof');

    const limited = await openWord(t, { content: { canReview: false } });
    limited.selectCell(1, 2);
    limited.click('word-table-layout');
    tableAction(limited, 'deleteColumn').click();
    await setImmediate();
    assert.equal(limited.requests.length, 0);
    assert.equal(limited.byId('object-dialog').open, true);
    assert.match(limited.byId('word-table-action-help').textContent, /Undo is unavailable/);
    assert.equal(limited.byId('object-apply').textContent, 'Delete');
    await limited.submit();
    assert.equal(limited.requests[0].tableEdit.kind, 'deleteColumn');
});

test('the context menu disables the last row, last column and splitting a single cell', async t => {
    const initialTable = { columns: [1200], rows: [{ cells: [cell('A', 0)] }] };
    const word = await openWord(t, { initialTable });
    rightClick(word, word.selectCell(0, 0));
    for (const action of ['Delete row', 'Delete column', 'Split merged cell']) {
        const command = menuItem(word, action);
        assert.equal(command.getAttribute('aria-disabled'), 'true');
        command.click();
    }
    await setImmediate();
    assert.equal(word.requests.length, 0);
    assert.equal(word.byId('object-dialog').open, false);
});

test('Table layout saves inline text before targeting the refreshed cell and keeps a failed draft', async t => {
    const word = await openWord(t, { respond({ objectEdit }, revision) {
        if (!objectEdit) return;
        const layout = structuredClone(revision.layout);
        layout.blocks[1].table.rows[1].cells[0] = cell(objectEdit.text, 2);
        return { layout };
    } });
    word.editor.querySelector('[data-table-paragraph="2"]').click();
    word.input('word-cell-text', 'Changed');
    word.click('word-cell-edit-layout');
    await setImmediate();
    assert.equal(word.byId('word-cell-edit').hidden, true);
    assert.equal(word.byId('object-dialog').open, true);
    assert.equal(word.byId('word-table-context').textContent, 'Row 2, column 3');
    tableAction(word, 'columnAfter').click();
    await setImmediate();
    assert.deepEqual(word.requests, [
        { version: 'v1', token: 'token-1', objectEdit: { text: 'Changed', tableParagraph: 2, source: 1 } },
        { version: 'v2', token: 'token-2', tableEdit: { kind: 'insertColumn', row: 1, column: 3, source: 1 } },
    ]);

    const locked = await openWord(t, { respond: () => new Response(null, { status: 423 }) });
    locked.editor.querySelector('[data-table-paragraph="1"]').click();
    locked.input('word-cell-text', 'Keep this draft');
    locked.click('word-table-layout');
    await setImmediate();
    assert.equal(locked.byId('object-dialog').open, false);
    assert.equal(locked.byId('word-cell-text').value, 'Keep this draft');
    assert.equal(locked.document.activeElement, locked.byId('word-cell-text'));
    assert.match(locked.byId('word-cell-error').textContent, /locked/);
    assert.equal(locked.requests.length, 1);
});

test('Table row controls enforce leading headers and save both states from the keyboard menu', async t => {
    const initialTable = { columns: [1200], rows: [
        { cells: [cell('A', 0)] }, { cantSplit: true, cells: [cell('B', 1)] },
    ] };
    const word = await openWord(t, { initialTable, respond({ tableEdit }, revision) {
        const layout = structuredClone(revision.layout);
        layout.blocks[1].table.rows[tableEdit.row][tableEdit.kind === 'rowHeader' ? 'header' : 'cantSplit'] = tableEdit.enabled;
        return { layout };
    } });
    const { editor, window, document, byId, requests } = word;
    word.selectCell(1, 0).focus();
    const header = byId('word-table-rowHeader');
    assert.equal(header.disabled, true);
    assert.match(wordCommands(word).reason(header), /preceding/);
    const text = editor.querySelector('[data-table-paragraph="1"]');
    text.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'F10', shiftKey: true, bubbles: true, cancelable: true }));
    menuItem(word, 'Table layout').click();
    assert.equal(tableAction(word, 'rowHeader').disabled, true);
    tableAction(word, 'rowCantSplit').click();
    assert.equal(document.activeElement, byId('word-table-row-setting'));
    assert.equal(document.activeElement.checked, true);
    assert.equal(byId('object-apply').disabled, true);
    word.click('word-table-row-setting');
    assert.equal(byId('save-status').textContent, 'Draft');
    await word.submit();
    assert.deepEqual(requests[0].tableEdit, { source: 1, row: 1, column: 0, kind: 'rowCantSplit', enabled: false });
    assert.equal(editor.querySelector('[data-word-cant-split]'), null);
    for (const row of [0, 1]) {
        word.selectCell(row, 0).focus();
        const command = byId('word-table-rowHeader');
        assert.equal(command.disabled, false);
        command.click();
        word.click('word-table-row-setting');
        await word.submit();
        assert.deepEqual(requests.at(-1).tableEdit, { source: 1, row, column: 0, kind: 'rowHeader', enabled: true });
        assert.equal(editor.querySelectorAll('thead tr').length, row + 1);
        assert.equal(document.activeElement, editor.querySelector(`th[data-row="${row}"]`));
    }
});

test('Cell margins and alignment use physical cell values and logical coordinates under a merge', async t => {
    const initialTable = structuredClone(table);
    const target = initialTable.rows[1].cells[0];
    target.padding = { top: 21, bottom: 0, left: 144, right: null };
    target.verticalAlign = 'bottom';
    initialTable.align = 'center';
    const word = await openWord(t, { initialTable, respond({ tableEdit, restore }, revision) {
        const layout = structuredClone(revision.layout);
        const grid = layout.blocks[1].table;
        const cell = grid.rows[1].cells[0];
        if (restore) grid.align = 'center';
        else if (tableEdit.kind === 'tableAlign') grid.align = tableEdit.align;
        else if (tableEdit.kind === 'cellVerticalAlign') cell.verticalAlign = tableEdit.align;
        else cell.padding = { ...cell.padding, top: 0, right: 145 };
        return { layout, history: 'proof-' + revision.version };
    } });
    const { byId, requests, editor, document } = word;
    word.selectCell(1, 2);
    word.click('word-table-layout');
    tableAction(word, 'cellMargins').click();
    assert.equal(document.activeElement, byId('word-table-margin-top'));
    assert.equal(document.activeElement.value, '1.05');
    assert.equal(byId('word-table-margin-right').value, '');
    assert.equal(byId('word-table-margin-left').value, '7.2');
    assert.equal(byId('word-table-margin-bottom').value, '0');
    word.input('word-table-margin-left', '7.20');
    assert.equal(byId('object-apply').disabled, true);
    word.input('word-table-margin-top', '0');
    word.input('word-table-margin-right', '1584.05');
    await word.submit();
    assert.equal(requests.length, 0);
    word.input('word-table-margin-right', '7.25');
    await word.submit();
    const address = { source: 1, row: 1, column: 2 };
    assert.deepEqual(requests[0].tableEdit, { ...address, kind: 'cellMargins', margins: { top: 0, right: 7.25 } });
    assert.equal(document.activeElement.style.paddingRight, '7.25pt');
    for (const [kind, field, before, align] of [
        ['cellVerticalAlign', 'word-table-cell-align', 'bottom', 'middle'],
        ['tableAlign', 'word-table-align', 'center', 'right'],
    ]) {
        word.click('word-table-' + kind);
        assert.equal(document.activeElement, byId(field));
        assert.equal(document.activeElement.value, before);
        assert.equal(byId('object-apply').disabled, true);
        word.input(field, align);
        await word.submit();
        assert.deepEqual(requests.at(-1).tableEdit, { ...address, kind, align });
        assert.equal(document.activeElement.style.verticalAlign, 'middle');
    }
    assert.equal(editor.querySelector('table').style.marginRight, '');
    word.click('undo');
    await setImmediate();
    assert.equal(requests.at(-1).restore, 'proof-v3');
    assert.equal(editor.querySelector('table').style.marginRight, 'auto');
});

test('A cell margin conflict retains the original and revised values for recovery', async t => {
    const initialTable = structuredClone(table);
    initialTable.rows[0].cells[0].padding = { top: 144 };
    const word = await openWord(t, { initialTable, respond: () => Response.json({}, { status: 409 }) });
    word.selectCell(0, 0);
    word.click('word-table-layout');
    tableAction(word, 'cellMargins').click();
    word.input('word-table-margin-top', '0');
    await word.submit();
    const [local, original] = reviewLocalObjectEdits(word).querySelectorAll('textarea');
    assert.match(local.value, /Cell margins.*margin top: 0/s);
    assert.match(original.value, /margin top: 7\.2/);
});

test('keyboard access reaches table layout from a cell and a conflict blocks writes', async t => {
    const word = await openWord(t, { respond: () => Response.json({}, { status: 409 }) });
    const { window, editor, byId, requests } = word;
    const text = editor.querySelector('[data-table-paragraph="2"]');
    text.focus();
    text.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'F10', shiftKey: true, bubbles: true, cancelable: true }));
    assert.equal(byId('word-object-menu').getAttribute('aria-label'), 'Table cell');
    menuItem(word, 'Edit cell text').dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'Escape', bubbles: true, cancelable: true,
    }));
    assert.equal(byId('word-object-menu'), null);
    assert.equal(word.document.activeElement, text);
    text.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'F10', shiftKey: true, bubbles: true, cancelable: true }));
    menuItem(word, 'Table layout').click();
    assert.equal(byId('object-title').textContent, 'Table layout');
    assert.ok(byId('object-dialog').classList.contains('word-layout-dialog'));
    assert.equal(byId('word-table-context').textContent, 'Row 2, column 3');
    tableAction(word, 'deleteRow').click();
    await setImmediate();
    assert.equal(byId('object-dialog').open, true);
    assert.match(byId('object-error').textContent, /Review your local edits before reopening/);
    assert.equal(byId('object-apply').disabled, true);
    const recovery = reviewLocalObjectEdits(word);
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /Delete row\nDocument block 2, row 2, column 3/);
    assert.match(original.value, /Original table layout[\s\S]*Rows: 2\nColumns: 3/);
    recovery.close();
    word.click('object-cancel');
    assert.equal(byId('object-dialog').querySelector('[aria-controls="editor-recovery"]'), null);
    assert.equal(word.document.querySelector('.editor-recovery-action').hidden, true);
    assert.equal(byId('word-insert-table').disabled, true);
    assert.equal(requests.length, 1);
    assert.match(editor.textContent, /Bottom right/);
});

test('right-click actions edit the targeted cell and use merged insertion boundaries', async t => {
    const word = await openWord(t);
    const { editor, byId, document, requests } = word;
    word.selectCell(1, 2);
    const merged = editor.querySelector('[data-table-paragraph="0"]');
    assert.equal(rightClick(word, merged), true);
    menuItem(word, 'Edit cell text').click();
    assert.equal(byId('word-cell-text').value, 'Merged');
    assert.equal(document.activeElement, byId('word-cell-text'));
    word.click('word-cell-cancel');

    assert.equal(rightClick(word, merged.closest('td')), true);
    menuItem(word, 'Insert row below').click();
    assert.equal(byId('object-dialog').open, false);
    await setImmediate();
    assert.deepEqual(requests[0].tableEdit, { kind: 'insertRow', row: 2, column: 0, source: 1 });
});

test('Word keeps native context menus for document text, links, selections and draft inputs', async t => {
    const word = await openWord(t);
    const { editor, byId, document, window } = word;
    const paragraph = editor.querySelector('[data-table-paragraph="0"]');
    const link = document.createElement('a');
    link.href = '#bookmark';
    paragraph.append(link);
    assert.equal(rightClick(word, editor.firstElementChild), false);
    assert.equal(rightClick(word, link), false);
    const selection = document.getSelection();
    selection.setBaseAndExtent(paragraph.firstChild, 0, paragraph.firstChild, 4);
    assert.equal(rightClick(word, paragraph), false);
    assert.equal(selection.toString(), 'Merg');
    selection.removeAllRanges();
    paragraph.click();
    const input = byId('word-cell-text');
    assert.equal(rightClick(word, input), false);
    assert.equal(input.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'ContextMenu', bubbles: true, cancelable: true,
    })), true);
    assert.equal(byId('word-object-menu'), null);
    assert.equal(byId('word-cell-edit').hidden, false);
});

test('offline table insertion can be reviewed and a successful retry clears recovery', async t => {
    const word = await openWord(t);
    const { byId, document, window, requests } = word;
    word.click('word-insert-table');
    let online = false;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    window.dispatchEvent(new window.Event('offline'));
    await word.submit();
    assert.equal(requests.length, 0);
    assert.match(byId('object-error').textContent, /offline/);
    const recovery = reviewLocalObjectEdits(word);
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /Insert table[\s\S]*Rows: 3\nColumns: 3/);
    assert.match(original.value, /No table inserted/);
    recovery.close();

    online = true;
    window.dispatchEvent(new window.Event('online'));
    await word.submit();
    assert.equal(requests.length, 1);
    assert.equal(byId('object-dialog').open, false);
    assert.equal(byId('object-dialog').querySelector('[aria-controls="editor-recovery"]'), null);
    assert.equal(document.querySelector('.editor-recovery-action').hidden, true);
});

test('nested table text and layout target the child when both tables have the same cell coordinates', async t => {
    const inner = { tableIndex: 1, canEditStructure: true, canInsertNestedTable: true,
        columns: [1200], rows: [{ cells: [cell('Inner', 1)] }] };
    const outerCell = cell('Outer before', 0);
    outerCell.paragraphs.push(...cell('Outer after', 2).paragraphs);
    outerCell.nestedTables = [{ beforeParagraph: 1, table: inner }];
    const initialTable = { columns: [2400], rows: [{ cells: [outerCell] }] };
    const word = await openWord(t, { initialTable, respond(body) {
        if (body.objectEdit) inner.rows[0].cells[0] = cell(body.objectEdit.text, 1);
    } });
    const { editor, byId, requests } = word;
    const outer = editor.querySelector('[data-word-cell][data-table-index="0"]');
    assert.deepEqual([...outer.children].map(element => element.tagName), ['P', 'TABLE', 'P']);
    outer.click();
    word.click('word-table-layout');
    assert.equal(tableAction(word, 'deleteTable').disabled, true);
    word.click('object-cancel');

    editor.querySelector('[data-table-paragraph="1"]').click();
    assert.equal(byId('word-cell-text').value, 'Inner');
    word.input('word-cell-text', 'Changed');
    word.click('word-cell-apply');
    await setImmediate();
    assert.deepEqual(requests[0], { version: 'v1', token: 'token-1',
        objectEdit: { source: 1, tableParagraph: 1, text: 'Changed' } });
    assert.equal(editor.querySelector('[data-table-paragraph="1"]').textContent, 'Changed');

    assert.equal(rightClick(word, editor.querySelector('[data-word-cell][data-table-index="1"]')), true);
    menuItem(word, 'Table layout').click();
    assert.equal(byId('word-table-context').textContent, 'Nested table, row 1, column 1');
    assert.equal(tableAction(word, 'deleteTable').disabled, false);
    tableAction(word, 'insertNested').click();
    assert.equal(byId('word-table-grid').hasAttribute('data-table-picker'), true);
    word.input('word-table-rows', '2');
    word.input('word-table-columns', '1');
    await word.submit();
    assert.deepEqual(requests[1], { version: 'v2', token: 'token-2',
        tableEdit: { source: 1, tableIndex: 1, kind: 'insertNested', row: 0, column: 0, rows: 2, columns: 1 } });

    editor.querySelector('[data-word-cell][data-table-index="1"]').click();
    word.click('word-table-layout');
    tableAction(word, 'cellPadding').click();
    assert.equal(byId('word-table-size-label').textContent, 'Cell padding (pt)');
    word.input('word-table-size', '0');
    await word.submit();
    assert.deepEqual(requests[2], { version: 'v3', token: 'token-3',
        tableEdit: { source: 1, tableIndex: 1, kind: 'cellPadding', row: 0, column: 0, size: 0 } });
    word.click('word-table-layout');
    tableAction(word, 'cellMargins').click();
    word.input('word-table-margin-bottom', '4.5');
    await word.submit();
    assert.deepEqual(requests[3].tableEdit,
        { source: 1, tableIndex: 1, kind: 'cellMargins', row: 0, column: 0, margins: { bottom: 4.5 } });
});

test('Tab saves before moving through nested cells and keeps the editor on a failed save', async t => {
    const first = cell('First nested', 1);
    first.paragraphs.push(...cell('Another paragraph in the same cell', 2).paragraphs);
    const protectedCell = cell('Protected', 3);
    protectedCell.paragraphs[0].canEditText = false;
    const inner = { tableIndex: 1, columns: [1200, 1200, 1200],
        rows: [{ cells: [first, protectedCell, cell('Last nested', 4)] }] };
    const outer = cell('Outer', 0);
    outer.nestedTables = [{ beforeParagraph: 1, table: inner }];
    const initialTable = { columns: [3600, 3600], rows: [{ cells: [outer, cell('After nesting', 5)] }] };
    let attempts = 0;
    const word = await openWord(t, { initialTable, respond(body) {
        assert.deepEqual(body.objectEdit, { source: 1, tableParagraph: 1, text: 'Updated first nested' });
        if (++attempts === 1) return Response.json({ error: 'Busy' }, { status: 423 });
        first.paragraphs[0].runs = [run(body.objectEdit.text)];
    } });
    const { editor, byId, document, window, requests } = word;
    const input = byId('word-cell-text');
    const press = (key, options = {}) => input.dispatchEvent(new window.KeyboardEvent('keydown', {
        key, bubbles: true, cancelable: true, ...options,
    }));
    editor.querySelector('[data-table-paragraph="1"]').click();
    word.input('word-cell-text', 'Updated first nested');
    press('Enter', { isComposing: true });
    assert.equal(requests.length, 0);

    press('Tab');
    await setImmediate();
    assert.equal(input.value, 'Updated first nested');
    assert.equal(document.activeElement, input);
    assert.match(byId('word-cell-error').textContent, /locked/);
    assert.equal(editor.querySelector('[data-table-paragraph="1"]').nextElementSibling, byId('word-cell-edit'));

    press('Tab');
    await setImmediate();
    assert.equal(requests.length, 2);
    assert.equal(input.value, 'Last nested');
    assert.equal(document.activeElement, input);
    press('Tab', { shiftKey: true });
    assert.equal(input.value, 'Updated first nested');
    press('Tab', { shiftKey: true });
    assert.equal(input.value, 'Outer');
    editor.querySelector('[data-table-paragraph="5"]').click();
    assert.equal(input.value, 'After nesting');
    word.input('word-cell-text', 'Discard this');
    press('Escape');
    assert.equal(byId('word-cell-edit').hidden, true);
    assert.equal(editor.querySelector('[data-table-paragraph="5"]').textContent, 'After nesting');
    assert.equal(requests.length, 2);
});

test('a narrowing cell stays inline and keeps its draft and actions accessible', async t => {
    const word = await openWord(t, { viewport: { offsetLeft: 20, offsetTop: 100, width: 390, height: 600 } });
    const { editor, document, byId, window, requests } = word;
    const target = editor.querySelector('[data-table-paragraph="1"]');
    const cell = target.closest('td');
    const form = byId('word-cell-edit');
    const input = byId('word-cell-text');
    const actions = byId('word-cell-actions');
    const layout = byId('word-cell-edit-layout');
    const toolbarLayout = byId('word-table-layout');
    const viewport = window.visualViewport;
    let cellWidth = 250;
    Object.defineProperty(input, 'clientWidth', { get: () => cellWidth });
    Object.defineProperty(document.documentElement, 'clientHeight', { value: 700 });
    const pressF10 = options => document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'F10', bubbles: true, cancelable: true, ...options,
    }));

    target.click();
    assert.equal(form.parentElement, cell);
    assert.equal(layout.disabled, false);
    word.input('word-cell-text', 'Keep this draft');
    input.setSelectionRange(2, 5);
    const people = document.querySelector('.editor-presence');
    people.hidden = false;
    people.querySelector('summary').click();
    assert.ok(people.open);
    assert.equal(form.hidden, false);
    assert.equal(byId('word-cell-error').textContent, '');
    people.querySelector('summary').click();
    cellWidth = 57;
    viewport.width = 220;
    viewport.height = 250;
    viewport.dispatchEvent(new window.Event('resize'));
    assert.equal(form.parentElement, cell);
    assert.equal(target.nextElementSibling, form);
    assert.equal(target.hasAttribute('data-word-inline-hidden'), true);
    assert.ok(cell.classList.contains('word-cell-editing'));
    assert.equal(actions.style.getPropertyValue('--word-cell-viewport-left'), '20px');
    assert.equal(actions.style.getPropertyValue('--word-cell-viewport-bottom'), '350px');
    assert.equal(actions.style.getPropertyValue('--word-cell-viewport-width'), '220px');
    assert.equal(document.activeElement, input);
    assert.equal(input.value, 'Keep this draft');
    assert.deepEqual([input.selectionStart, input.selectionEnd], [2, 5]);
    assert.equal(byId('word-cell-layout').hidden, true);
    assert.equal(layout.disabled, false);
    assert.equal(toolbarLayout.disabled, false);
    assert.equal(toolbarLayout.hasAttribute('title'), false);
    pressF10({ shiftKey: true });
    assert.equal(byId('object-dialog').open, false);
    assert.equal(input.value, 'Keep this draft');

    pressF10({ altKey: true });
    assert.equal(document.activeElement, byId('word-cell-apply'));
    pressF10({ altKey: true });
    assert.equal(document.activeElement, input);
    assert.deepEqual([input.selectionStart, input.selectionEnd], [2, 5]);
    pressF10({ altKey: true });
    document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'Escape', bubbles: true, cancelable: true,
    }));
    assert.equal(form.hidden, true);
    assert.equal(cell.classList.contains('word-cell-editing'), false);
    assert.equal(document.activeElement, target);
    assert.equal(requests.length, 0);

    target.click();
    assert.equal(form.parentElement, cell);
    pressF10({ altKey: true });
    assert.equal(document.activeElement, byId('word-cell-cancel'));
    pressF10({ altKey: true });
    pressF10({ shiftKey: true });
    assert.equal(form.hidden, false);
    assert.equal(byId('object-dialog').open, false);
    assert.equal(toolbarLayout.disabled, false);
    toolbarLayout.click();
    assert.equal(form.hidden, true);
    assert.equal(byId('object-dialog').open, true);
    assert.equal(byId('word-table-context').textContent, 'Row 1, column 3');
    word.click('object-cancel');
    assert.equal(document.activeElement, cell);
    assert.equal(requests.length, 0);

    target.click();
    layout.click();
    assert.equal(form.hidden, true);
    assert.equal(byId('object-dialog').open, true);
});

test('cell text uses the paragraph geometry until the edited text needs more room', async t => {
    const { editor, byId, input: setInput, requests, window } = await openWord(t);
    const target = editor.querySelector('[data-table-paragraph="1"]');
    const input = byId('word-cell-text');
    const form = byId('word-cell-edit');
    target.style.cssText += 'font-family: Georgia; font-size: 15pt; line-height: 24px; text-align: right; ' +
        'margin: 2px 3px; padding-left: 4px; border-bottom: 1px solid black;';
    Object.defineProperty(target, 'currentCSSZoom', { value: 1.25 });
    target.getBoundingClientRect = () => new window.DOMRect(100, 100, 160, 31.25);
    Object.defineProperty(input, 'clientWidth', { value: 128 });
    Object.defineProperty(input, 'scrollHeight', { get: () => input.value.includes('\n') ? 48 : 24 });
    target.click();

    assert.equal(input.form, form);
    assert.equal(form.style.marginTop, '2px');
    assert.equal(form.style.marginLeft, '3px');
    assert.equal(input.style.fontFamily, 'Georgia');
    assert.equal(input.style.fontSize, '15pt');
    assert.equal(input.style.lineHeight, '24px');
    assert.equal(input.style.textAlign, 'right');
    assert.equal(input.style.whiteSpace, 'pre-wrap');
    assert.equal(input.style.paddingLeft, '4px');
    assert.equal(input.style.height, '25px');
    const help = byId(input.getAttribute('aria-describedby'));
    assert.ok(help.classList.contains('visually-hidden'));
    assert.match(help.textContent, /Esc cancels/);

    setInput(input.id, 'Longer text\nAnother line');
    assert.equal(input.style.height, '49px');
    setInput(input.id, 'Top right');
    assert.equal(input.style.height, '25px');
    byId('word-cell-cancel').click();
    assert.equal(input.hasAttribute('style'), false);
    assert.equal(target.hasAttribute('data-word-inline-hidden'), false);
    assert.equal(requests.length, 0);
});

test('selecting a read-only nested cell clears parent layout selection', async t => {
    const outerCell = cell('Outside', 0);
    outerCell.nestedTables = [{ beforeParagraph: 1, table: { tableIndex: 1, columns: [1200],
        rows: [{ cells: [cell('Read only layout', 1)] }] } }];
    const word = await openWord(t, { initialTable: { columns: [2400], rows: [{ cells: [outerCell] }] } });
    assert.equal(word.byId('word-table-layout').hidden, false);
    assert.equal(word.byId('word-table-layout').disabled, true);
    word.selectCell(0, 0);
    assert.equal(word.byId('word-table-layout').hidden, false);
    assert.equal(word.byId('word-cell-layout').hidden, false);
    assert.equal(word.byId('word-table-layout').disabled, false);
    word.editor.querySelector('td td').click();
    assert.equal(word.byId('word-table-layout').hidden, false);
    assert.equal(word.byId('word-cell-layout').hidden, true);
    assert.equal(word.byId('word-table-layout').disabled, true);
});

async function waitForUpload(word) {
    for (let attempt = 0; attempt < 12 && word.byId('word-insert-picture').disabled; attempt++) await setImmediate();
}

function pictureTransfer({ editor, window }, type, data, target = editor) {
    const event = new window.MouseEvent(type, { bubbles: true, cancelable: true, clientX: 45, clientY: 87 });
    event[type === 'paste' ? 'clipboardData' : 'dataTransfer'] = data;
    assert.equal(target.dispatchEvent(event), false);
}

function pictureFile({ window }, data = uploadedPng, type = 'image/png') {
    return new window.File([Buffer.from(data, 'base64')], 'image', { type });
}

async function finishPictureRead({ byId }) {
    for (let attempt = 0; attempt < 12 && byId('object-edit-status').textContent === 'Loading picture…'; attempt++)
        await setImmediate();
    await setImmediate();
}

test('picture paste saves pending text first, inserts at the caret and supports keyboard undo', async t => {
    let saved;
    const word = await openWord(t, { respond(body, revision) {
        if (body.paragraphs) return { paragraphs: body.paragraphs, history: 'text' };
        if (body.restore) return { ...saved, history: 'restored' };
        saved = revision;
        return { history: 'inserted', paragraphs: [paragraph(0, 'Hi'), paragraph(1, '', true), paragraph(2, 'First')],
            layout: { blocks: [{}, { picture: originalPicture }, {}] } };
    } });
    const { editor, window, document, byId, requests } = word;
    editor.focus();
    pictureTransfer(word, 'paste', { getData: type => type === 'text/plain' ? 'Hi' : '' });
    pictureTransfer(word, 'paste', { items: [{ kind: 'file', getAsFile: () => pictureFile(word) }],
        getData: () => '<img src="https://invalid.test/image">' });
    await finishPictureRead(word);
    assert.equal(requests[0].paragraphs[0].runs.map(r => r.text).join(''), 'HiFirst');
    assert.deepEqual(requests[1], { version: 'v2', token: 'token-2', history: 'text',
        pictureInsert: { source: 0, offset: 2, data: uploadedPng, alt: '', width: 500, height: 250 } });
    assert.equal(byId('object-dialog').open, false);
    assert.equal(document.activeElement, editor);
    assert.equal(document.getSelection().anchorNode.textContent, 'First');
    assert.equal(document.getSelection().anchorOffset, 0);
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true }));
    await setImmediate();
    assert.equal(requests[2].restore, 'inserted');
    assert.match(editor.textContent, /^HiFirst/);
    assert.equal(editor.querySelector('img'), null);
});

test('a failed text save stops picture paste and keeps the original recovery controls', async t => {
    const word = await openWord(t, { respond: () => Response.json({ error: 'Conflict' }, { status: 409 }) });
    await insertParagraph(word);
    pictureTransfer(word, 'paste', { files: [pictureFile(word)] });
    await finishPictureRead(word);
    assert.equal(word.requests.length, 1);
    assert.ok(word.requests[0].paragraphs);
    assert.match(word.byId('notice-text').textContent, /Copy your edits/);
    assert.equal(word.byId('copy-text').hidden, false);
    assert.equal(word.byId('save-status').textContent, 'Reload required');
});

test('JPEG file drops use the pointer in body text even when a table cell had focus', async t => {
    const word = await openWord(t);
    const { editor, document, window, requests } = word;
    word.selectCell(0, 0);
    const last = editor.lastElementChild;
    const text = document.createTreeWalker(last, window.NodeFilter.SHOW_TEXT).nextNode();
    document.elementFromPoint = () => last;
    document.caretPositionFromPoint = (x, y) => x === 45 && y === 87 ? { offsetNode: text, offset: 3 } : null;
    const transfer = { types: ['Files'] };
    pictureTransfer(word, 'dragover', transfer, last);
    assert.equal(transfer.dropEffect, 'copy');
    const data = '/9j/2Q==';
    pictureTransfer(word, 'drop', { files: [pictureFile(word, data, 'image/jpeg')] }, last);
    await finishPictureRead(word);
    assert.deepEqual(requests[0].pictureInsert, { source: 2, offset: 3, data, alt: '', width: 500, height: 250 });
});

test('picture transfers reject unsafe targets, HTML-only images, unsupported files and review modes', async t => {
    const word = await openWord(t, { decodeImage(image) { image.naturalWidth = 8193; image.onload(); } });
    const { editor, document, window, byId, requests } = word;
    const file = pictureFile(word);
    const notice = byId('notice-text');
    editor.focus();
    const before = editor.textContent;
    pictureTransfer(word, 'paste', { getData: type => type === 'text/html' ? '<p><img src="https://invalid.test/"></p>' : '' });
    assert.match(notice.textContent, /Copy the picture itself/);
    pictureTransfer(word, 'drop', { files: [file] }, editor.querySelector('td'));
    assert.match(notice.textContent, /editable body text/);
    document.elementFromPoint = () => null;
    pictureTransfer(word, 'drop', { files: [file] });
    pictureTransfer(word, 'drop', { types: ['text/uri-list'] });
    pictureTransfer(word, 'paste', { files: [file, file] });
    assert.match(notice.textContent, /one PNG or JPEG/);
    pictureTransfer(word, 'paste', { files: [new window.File([new Uint8Array(1500000)], 'large.png')] });
    assert.match(notice.textContent, /1.4 MiB/);
    pictureTransfer(word, 'paste', { files: [new window.File(['<svg/>'], 'fake.png', { type: 'image/png' })] });
    await finishPictureRead(word);
    assert.match(notice.textContent, /PNG or JPEG/);
    pictureTransfer(word, 'paste', { files: [file] });
    await finishPictureRead(word);
    assert.match(notice.textContent, /8,192 pixels/);
    for (const mode of ['suggesting', 'viewing']) {
        word.input('review-mode', mode, 'change');
        pictureTransfer(word, 'paste', { files: [file] });
        assert.match(notice.textContent, /Editing mode/);
    }
    assert.equal(editor.textContent, before);
    assert.equal(editor.querySelector('img'), null);
    assert.deepEqual(requests, []);
});

test('a clipboard bitmap accompanying a table leaves table text paste in the cell editor', async t => {
    const word = await openRichTable(t);
    const files = [pictureFile(word)];
    pictureTransfer(word, 'paste', { files, getData: type => type === 'text/plain' ? 'Budget' :
        '<table><tr><td>Budget</td></tr></table>' }, word.rich);
    assert.equal(word.rich.textContent, 'Budget');
    pictureTransfer(word, 'paste', { files }, word.rich);
    assert.equal(word.rich.textContent, 'Budget');
    assert.deepEqual(word.requests, []);
});

test('moving the caret during picture decoding cancels the paste without opening a draft', async t => {
    let decode;
    const word = await openWord(t, { decodeImage(image) { decode = image.onload; } });
    const { editor, window, document, byId, requests } = word;
    editor.focus();
    pictureTransfer(word, 'paste', { files: [pictureFile(word)] });
    for (let attempt = 0; attempt < 12 && !decode; attempt++) await setImmediate();
    const text = document.createTreeWalker(editor.querySelector('p'), window.NodeFilter.SHOW_TEXT).nextNode();
    document.getSelection().collapse(text, 3);
    document.dispatchEvent(new window.Event('selectionchange'));
    decode();
    await setImmediate();
    assert.deepEqual(requests, []);
    assert.match(byId('notice-text').textContent, /insertion point changed/);
    assert.equal(byId('object-dialog').open, false);
    assert.equal(document.getSelection().anchorOffset, 3);
});

test('Insert picture opens the file chooser directly, cancels cleanly and inserts a fitted image', async t => {
    const word = await openWord(t, { respond({ pictureInsert }, revision) {
        if (!pictureInsert) return;
        const picture = { ...originalPicture, ...pictureInsert, dataUrl: 'data:image/png;base64,' + pictureInsert.data };
        return {
            paragraphs: [...revision.paragraphs.slice(0, 2), paragraph(2, '', true), paragraph(3, 'Last')],
            layout: { ...revision.layout, blocks: [{}, { table }, { picture }, {}] },
        };
    } });
    const { byId, window, editor, document } = word;
    let opened = 0;
    const file = byId('word-picture-file');
    file.addEventListener('click', () => opened++);
    const selected = word.selectCell(1, 2);
    word.click('word-insert-picture');
    assert.equal(opened, 1);
    assert.equal(byId('object-dialog').open, false);
    file.dispatchEvent(new window.Event('cancel', { bubbles: true }));
    assert.equal(document.activeElement, selected);
    assert.equal(byId('word-insert-picture').disabled, false);
    assert.equal(word.requests.length, 0);
    word.click('word-insert-picture');
    assert.equal(opened, 2);
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    assert.equal(byId('object-dialog').open, false);
    await waitForUpload(word);
    assert.deepEqual(word.requests, [{
        version: 'v1', token: 'token-1',
        pictureInsert: { source: 1, data: uploadedPng, alt: '', width: 500, height: 250 },
    }]);
    assert.equal(byId('object-dialog').open, false);
    const image = editor.querySelector('img[data-object-edit="picture"]');
    assert.equal(document.activeElement, image);
    image.click();
    word.input('object-alt', 'A diagram');
    await word.submit();
    assert.deepEqual(word.requests[1].objectEdit, { source: 2, alt: 'A diagram' });
});

test('JPEG insertion respects the page height and needs no confirmation', async t => {
    const word = await openWord(t, { page: { width: 600, height: 200, top: 50, right: 50, bottom: 50, left: 50 } });
    const data = '/9j/2Q==';
    word.click('word-insert-picture');
    word.chooseFile(Buffer.from(data, 'base64'), 'image/jpeg');
    await waitForUpload(word);
    assert.equal(word.byId('object-dialog').open, false);
    assert.deepEqual(word.requests[0].pictureInsert, { source: 0, offset: 0, data, alt: '', width: 200, height: 100 });
});

test('table deletion and picture insertion share undo proofs and redo without another upload', async t => {
    const previous = new Map();
    const restores = Array.from({ length: 4 }, () => Promise.withResolvers());
    let restored = 0;
    const word = await openWord(t, { async respond(body, revision) {
        const history = 'proof-' + revision.version;
        previous.set(history, revision);
        if (body.restore) {
            await restores[restored++].promise;
            return { ...previous.get(body.restore), history };
        }
        const { paragraphs, layout } = structuredClone(revision);
        if (body.tableEdit) {
            paragraphs.splice(1, 1);
            layout.blocks.splice(1, 1);
        } else {
            paragraphs.splice(1, 0, paragraph(1, '', true));
            layout.blocks.splice(1, 0, { picture: originalPicture });
        }
        return { history, layout, paragraphs: paragraphs.map((block, source) => ({ ...block, source })) };
    } });
    const { byId, document, editor, requests, window } = word;
    word.selectCell(1, 2);
    word.click('word-table-layout');
    tableAction(word, 'deleteTable').click();
    await word.submit();
    assert.equal(editor.querySelector('.word-table'), null);
    word.click('word-insert-picture');
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    await waitForUpload(word);
    assert.ok(editor.querySelector('img'));
    assert.equal(requests[1].history, 'proof-v1');

    editor.focus();
    word.click('undo');
    await setImmediate();
    assert.equal(byId('undo').disabled, false);
    assert.equal(byId('redo').disabled, false);
    const historyKey = (key, shiftKey = false) => editor.dispatchEvent(new window.KeyboardEvent('keydown', {
        key, ctrlKey: true, shiftKey, repeat: true, bubbles: true, cancelable: true,
    }));
    assert.equal(historyKey('z'), false);
    word.click('redo');
    assert.equal(historyKey('z', true), false);
    assert.equal(requests.length, 3);

    for (const [i, [target, hasTable, hasPicture]] of [
        [2, false, false], [1, true, false], [4, false, false], [3, false, true],
    ].entries()) {
        const n = i + 3;
        assert.equal(requests.length, n);
        assert.deepEqual(requests[n - 1], {
            version: 'v' + n, token: 'token-' + n, history: 'proof-v' + (n - 1), restore: 'proof-v' + target,
        });
        restores[i].resolve();
        await setImmediate();
        assert.equal(Boolean(editor.querySelector('.word-table')), hasTable);
        assert.equal(Boolean(editor.querySelector('img')), hasPicture);
        assert.equal(document.activeElement, editor);
    }
    assert.equal(byId('redo').disabled, true);
});

test('unsupported and over-limit files cannot be submitted', async t => {
    const word = await openWord(t, { decodeImage(image) { image.onerror(); } });
    word.click('word-insert-picture');
    word.chooseFile(new Uint8Array(1_500_000));
    const notice = word.byId('notice-text');
    assert.match(notice.textContent, /under 1.4 MiB/);
    assert.equal(notice.getAttribute('role'), 'status');
    word.click('word-insert-picture');
    word.chooseFile('Invalid image');
    await waitForUpload(word);
    assert.match(notice.textContent, /Choose a PNG or JPEG picture/);
    word.click('word-insert-picture');
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    await waitForUpload(word);
    assert.match(notice.textContent, /could not be opened/);
    assert.equal(word.byId('object-dialog').open, false);
    assert.equal(word.byId('word-insert-picture').disabled, false);
    assert.equal(word.requests.length, 0);
});

function pictureInTable(picture) {
    const tableWithPicture = structuredClone(table);
    Object.assign(tableWithPicture.rows[1].cells[0].paragraphs[0], {
        picture: { ...picture }, runs: [], canEditText: false,
    });
    return tableWithPicture;
}

function picturePointer(word, image, width = 160) {
    const handle = image.nextElementSibling;
    assert.ok(handle?.matches('.word-picture-handle'));
    handle.setPointerCapture = id => assert.equal(id, 1);
    image.getBoundingClientRect = () => new word.window.DOMRect(10, 20, width, width / 2);
    return (type, x = 0, y = 0) => tablePointer(word, handle, type, 10 + width + x, 20 + width / 2 + y);
}

test('dragging a document picture at 150% previews in place and saves one undoable resize after typing', async t => {
    const word = await openWord(t, { initialPicture: originalPicture, respond(body, revision) {
        const history = 'proof-' + revision.version;
        if (body.paragraphs) return { history,
            paragraphs: body.paragraphs.map((item, source) => ({ ...item, source })),
            layout: { ...revision.layout, blocks: body.paragraphs.map(item => revision.layout.blocks[item.source] ?? {}) } };
        const layout = structuredClone(revision.layout);
        const picture = layout.blocks[3].picture;
        if (body.restore) Object.assign(picture, originalPicture);
        else Object.assign(picture, { width: body.objectEdit.width, height: body.objectEdit.height });
        return { history, layout };
    } });
    const { editor, document, byId, requests } = word;
    await insertParagraph(word);
    const image = editor.querySelector('img');
    Object.defineProperty(image, 'currentCSSZoom', { value: 1.5 });
    const pointer = picturePointer(word, image, 240);
    assert.ok(pointer('pointerdown'));
    pointer('pointermove', 80, 40);
    const guide = document.querySelector('.word-picture-guide');
    assert.equal(guide.textContent, '160 × 80 pt');
    assert.equal(guide.style.width, '320px');
    assert.equal(image.style.width, '120pt');
    assert.equal(requests.length, 0);
    assert.equal(byId('object-dialog').open, false);
    pointer('pointerup', 80, 40);
    await setImmediate();
    assert.equal(guide.isConnected, false);
    assert.equal(requests.length, 2, byId('object-error').textContent);
    assert.ok(requests[0].paragraphs);
    assert.deepEqual(requests[1], { version: 'v2', token: 'token-2', history: 'proof-v1',
        objectEdit: { source: 3, width: 160, height: 80 } });
    assert.equal(byId('object-dialog').open, false);
    assert.equal(editor.querySelector('img').style.width, '160pt');
    word.click('undo');
    await setImmediate();
    assert.equal(requests[2].restore, 'proof-v2');
    assert.equal(editor.querySelector('img').style.width, '120pt');
    assert.ok(editor.querySelector('.word-picture-handle'));
});

test('picture drags cancel on Escape, capture loss, pointercancel and replacement of the rendered target', async t => {
    const word = await openWord(t, { initialPicture: originalPicture });
    const { editor, document, window, byId, requests } = word;
    const pointer = picturePointer(word, editor.querySelector('img'));
    const range = document.createRange();
    range.selectNode(editor.querySelector('img'));
    document.getSelection().addRange(range);
    assert.equal(pointer('pointerdown'), false);
    document.getSelection().removeAllRanges();
    for (const reason of ['Escape', 'lostpointercapture', 'pointercancel', 'rerender']) {
        pointer('pointerdown');
        pointer('pointermove', -200, -100);
        assert.equal(document.querySelector('.word-picture-guide').textContent, '2 × 1 pt');
        if (reason === 'Escape') document.dispatchEvent(new window.KeyboardEvent('keydown', { key: reason }));
        else if (reason === 'rerender') {
            word.input('review-mode', 'viewing', 'change');
            assert.equal(editor.querySelector('.word-picture-handle'), null);
            assert.equal(document.querySelector('.word-picture-guide'), null);
            tablePointer(word, document, 'pointerup', 400, 200);
        } else pointer(reason);
        assert.equal(document.querySelector('.word-picture-guide'), null);
        pointer('pointerup', -200, -100);
    }
    await setImmediate();
    assert.equal(requests.length, 0);
    assert.equal(byId('object-dialog').open, false);
});

test('a picture changed during a text flush cannot receive an earlier drag', async t => {
    const word = await openWord(t, { initialPicture: originalPicture, respond({ paragraphs }, revision) {
        const blocks = paragraphs.map(item => revision.layout.blocks[item.source] ?? {});
        blocks[blocks.length - 1] = { picture: { ...originalPicture, canEdit: false } };
        return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { ...revision.layout, blocks } };
    } });
    await insertParagraph(word);
    const pointer = picturePointer(word, word.editor.querySelector('img'));
    pointer('pointerdown');
    pointer('pointerup', 40, 20);
    await setImmediate();
    assert.equal(word.requests.length, 1);
    assert.ok(word.requests[0].paragraphs);
    assert.match(word.byId('object-error').textContent, /object changed/);
    assert.equal(word.byId('object-apply').disabled, true);
});

test('a constrained table picture keeps the pending description and size limits without resizing its cell', async t => {
    const word = await openWord(t, { initialTable: pictureInTable(originalPicture) });
    const { editor, byId, requests } = word;
    const image = editor.querySelector('img');
    const pointer = picturePointer(word, image, 80);
    image.click();
    word.input('object-alt', 'Updated description');
    pointer('pointerdown');
    pointer('pointerup', 40, 20);
    assert.equal(byId('word-picture-size').textContent, '180 × 90 pt');
    pointer('pointerdown');
    pointer('pointerup', 2000, 1000);
    assert.equal(byId('word-picture-size').textContent, '1440 × 720 pt');
    assert.equal(requests.length, 0);
    await word.submit();
    assert.deepEqual(requests[0].objectEdit, {
        source: 1, tableParagraph: 2, width: 1440, height: 720, alt: 'Updated description',
    });
});

test('document resize requires a writable editable picture and keeps a failed draft in its properties panel', async t => {
    for (const options of [{ canWrite: false }, { canEdit: false }, { initialPicture: { ...originalPicture, canEdit: false } }]) {
        const word = await openWord(t, { initialPicture: originalPicture, ...options });
        assert.equal(word.editor.querySelector('.word-picture-handle'), null);
    }
    const word = await openWord(t, { initialPicture: originalPicture, respond: () => new Response(null, { status: 409 }) });
    const pointer = picturePointer(word, word.editor.querySelector('img'));
    pointer('pointerdown');
    pointer('pointerup', 40, 20);
    await setImmediate();
    assert.equal(word.requests.length, 1);
    assert.equal(word.byId('object-dialog').open, true);
    assert.equal(word.byId('word-picture-size').textContent, '150 × 75 pt');
    assert.equal(word.byId('object-apply').disabled, true);
    assert.match(reviewLocalObjectEdits(word).querySelector('textarea').value, /Size: 150 × 75 pt/);
});

async function waitForPicture(word, url) {
    const image = word.byId('word-picture-image');
    for (let attempt = 0; attempt < 8 && image.getAttribute('src') !== url; attempt++) await setImmediate();
    assert.equal(image.getAttribute('src'), url, word.byId('object-error').textContent);
}

test('changing a table picture targets its paragraph and keeps the saved dimensions and description', async t => {
    const url = `data:image/png;base64,${uploadedPng}`;
    const word = await openWord(t, {
        initialTable: pictureInTable(originalPicture), initialPicture: originalPicture,
        respond(body, revision) {
            const layout = structuredClone(revision.layout);
            layout.blocks[1].table.rows[1].cells[0].paragraphs[0].picture.dataUrl = url;
            return { layout };
        },
    });
    const { editor, byId, document, window, requests } = word;
    const picture = editor.querySelector('img[data-table-paragraph="2"]');
    picture.focus();
    assert.equal(picture.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'ContextMenu', bubbles: true, cancelable: true,
    })), false);
    assert.equal(byId('word-object-menu').getAttribute('aria-label'), 'Picture');
    menuItem(word, 'Replace picture').click();
    assert.equal(document.activeElement, byId('word-picture-file'));
    assert.equal(byId('word-picture-image').getAttribute('src'), originalPicture.dataUrl);
    assert.equal(byId('word-picture-file-label').textContent, 'Change picture');
    assert.match(byId('word-picture-replacement-help').textContent, /may stay embedded/);
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    assert.equal(byId('object-apply').disabled, true);
    await waitForPicture(word, url);
    assert.equal(byId('word-picture-size').textContent, '120 × 60 pt');
    assert.equal(byId('object-width').value, '120');
    assert.equal(byId('object-alt').value, 'Original picture');
    assert.equal(requests.length, 0);
    await word.submit();
    assert.deepEqual(requests, [{
        version: 'v1', token: 'token-1', objectEdit: { source: 1, tableParagraph: 2, data: uploadedPng },
    }]);
    assert.equal(document.activeElement, editor.querySelector('img[data-table-paragraph="2"]'));
    assert.equal(document.activeElement.getAttribute('src'), url);
    assert.equal(editor.querySelector('img:not([data-table-paragraph])').getAttribute('src'), originalPicture.dataUrl);
    assert.equal(byId('word-picture-image').hasAttribute('src'), false);
});

test('invalid replacement blocks Apply and cancelling the replacement leaves a properties-only draft', async t => {
    const word = await openWord(t, { initialPicture: { ...originalPicture, width: 0.50432, height: 60.12345 } });
    const { editor, byId, document, window, requests } = word;
    editor.querySelector('img[data-object-edit]').click();
    assert.equal(byId('object-width').value, '0.5');
    assert.equal(byId('object-height').value, '60.12');
    assert.equal(byId('word-picture-size').textContent, '0.5 × 60.12 pt');
    assert.equal(byId('word-picture-frame').style.getPropertyValue('--picture-preview-ratio'), '0.50432 / 60.12345');
    assert.equal(byId('object-apply').disabled, true);
    assert.equal(byId('save-status').dataset.state, 'saved');
    word.input('object-alt', 'Updated description');
    assert.equal(byId('save-status').textContent, 'Draft');
    assert.equal(window.dispatchEvent(new window.Event('beforeunload', { cancelable: true })), false);
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    await waitForPicture(word, `data:image/png;base64,${uploadedPng}`);
    word.chooseFile('Invalid image');
    for (let attempt = 0; attempt < 8 && !byId('object-error').textContent; attempt++) await setImmediate();
    assert.match(byId('object-error').textContent, /Choose a PNG or JPEG picture/);
    assert.equal(byId('word-picture-image').getAttribute('src'), originalPicture.dataUrl);
    assert.equal(byId('object-apply').disabled, true);
    await word.submit();
    assert.equal(requests.length, 0);
    word.click('word-picture-reset');
    assert.equal(document.activeElement, byId('word-picture-file'));
    assert.equal(byId('object-error').textContent, '');
    assert.equal(byId('object-apply').disabled, false);
    await word.submit();
    assert.deepEqual(requests, [{
        version: 'v1', token: 'token-1', objectEdit: { source: 2, alt: 'Updated description' },
    }]);
});

test('new file selection, cancellation and discard ignore results from previous picture loads', async t => {
    const decodes = [];
    const word = await openWord(t, {
        initialPicture: originalPicture,
        decodeImage(image, url) {
            decodes.push({ image, url, finish: image.onload });
        },
    });
    const { editor, byId, window, document, requests } = word;
    const target = editor.querySelector('img[data-object-edit]');
    const choose = async (data, type = 'image/png') => {
        const index = decodes.length;
        word.chooseFile(Buffer.from(data, 'base64'), type);
        for (let attempt = 0; attempt < 8 && !decodes[index]; attempt++) await setImmediate();
        assert.ok(decodes[index], byId('object-error').textContent);
        return decodes[index];
    };
    target.click();
    const first = await choose(uploadedPng);
    const second = await choose('/9j/2Q==', 'image/jpeg');
    assert.equal(first.image.onload, null);
    second.finish();
    first.finish();
    await waitForPicture(word, second.url);
    const third = await choose(uploadedPng);
    assert.equal(byId('word-picture-reset').textContent, 'Cancel loading picture');
    word.click('word-picture-reset');
    assert.equal(third.image.onload, null);
    third.finish();
    await setImmediate();
    assert.equal(byId('word-picture-image').getAttribute('src'), originalPicture.dataUrl);
    assert.equal(byId('object-apply').disabled, true);

    const discarded = await choose(uploadedPng);
    const back = new window.Event('beforeunload', { cancelable: true });
    window.dispatchEvent(back);
    assert.equal(back.defaultPrevented, true);
    const dialog = byId('object-dialog');
    dialog.dispatchEvent(new window.Event('cancel', { cancelable: true }));
    assert.equal(dialog.open, true);
    assert.equal(document.activeElement, byId('object-cancel'));
    word.click('object-cancel');
    assert.equal(discarded.image.onload, null);
    target.click();
    discarded.finish();
    await setImmediate();
    assert.equal(byId('word-picture-image').getAttribute('src'), originalPicture.dataUrl);
    assert.equal(byId('object-apply').disabled, true);
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    word.click('word-picture-reset');
    await setImmediate();
    assert.equal(decodes.length, 4);
    assert.equal(requests.length, 0);
});

test('the resize handle syncs pointer and keyboard sizing with the aspect lock and Apply', async t => {
    const word = await openWord(t, { initialPicture: originalPicture });
    const { window, byId, editor, requests } = word;
    editor.querySelector('img[data-object-edit]').click();
    const handle = byId('word-picture-resize');
    handle.setPointerCapture = pointerId => assert.equal(pointerId, 1);
    byId('word-picture-frame').getBoundingClientRect = () => ({ width: 120 });
    const pointer = (type, x, y) => {
        const event = new window.MouseEvent(type, { clientX: x, clientY: y, cancelable: true });
        Object.defineProperty(event, 'pointerId', { value: 1 });
        handle.dispatchEvent(event);
    };
    pointer('pointerdown', 120, 60);
    pointer('pointermove', 160, 80);
    assert.equal(byId('word-picture-size').textContent, '160 × 80 pt');
    pointer('pointercancel', 160, 80);
    assert.equal(byId('word-picture-size').textContent, '120 × 60 pt');
    assert.equal(byId('object-apply').disabled, true);

    pointer('pointerdown', 120, 60);
    pointer('pointermove', 160, 80);
    pointer('pointerup', 160, 80);
    assert.equal(byId('object-width').value, '160');
    assert.equal(byId('object-height').value, '80');
    word.click('object-lock');
    handle.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'ArrowDown', shiftKey: true }));
    assert.equal(byId('object-width').value, '160');
    assert.equal(byId('object-height').value, '90');
    assert.equal(byId('word-picture-size').textContent, '160 × 90 pt');
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    await waitForPicture(word, `data:image/png;base64,${uploadedPng}`);
    assert.equal(byId('word-picture-size').textContent, '160 × 90 pt');
    assert.equal(requests.length, 0);
    await word.submit();
    assert.deepEqual(requests, [{
        version: 'v1', token: 'token-1', objectEdit: { source: 2, width: 160, height: 90, data: uploadedPng },
    }]);
});

test('replacement conflicts keep the draft available for recovery without image data', async t => {
    const word = await openWord(t, {
        initialPicture: originalPicture, respond: () => new Response(null, { status: 409 }),
    });
    const { byId, editor, requests } = word;
    editor.querySelector('img[data-object-edit]').click();
    const url = `data:image/png;base64,${uploadedPng}`;
    word.chooseFile(Buffer.from(uploadedPng, 'base64'));
    await waitForPicture(word, url);
    await word.submit();
    assert.equal(byId('object-dialog').open, true);
    assert.equal(byId('object-apply').disabled, true);
    assert.equal(byId('word-picture-image').getAttribute('src'), url);
    assert.equal(requests.length, 1);
    const recovery = reviewLocalObjectEdits(word);
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /Replace picture[\s\S]*Size: 120 × 60 pt[\s\S]*Reselect it/);
    assert.match(original.value, /Original picture[\s\S]*Size: 120 × 60 pt/);
    for (const { value } of [local, original]) {
        assert.ok(!value.includes(uploadedPng));
        assert.ok(!value.includes('data:image/'));
    }
});

test('picture insertion transport failure keeps only text in recovery', async t => {
    const word = await openWord(t, { respond() { throw new TypeError('Connection lost'); } });
    const { byId, document, requests } = word;
    word.click('word-insert-picture');
    const fileName = 'private-image.png';
    word.chooseFile(Buffer.from(uploadedPng, 'base64'), 'image/png', fileName);
    await waitForPicture(word, `data:image/png;base64,${uploadedPng}`);
    await setImmediate();
    assert.equal(requests.length, 1);
    assert.equal(byId('object-dialog').open, true);
    assert.equal(byId('object-apply').disabled, true);
    assert.match(byId('object-error').textContent, /may have saved your changes/);
    const recovery = reviewLocalObjectEdits(word);
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /Insert picture[\s\S]*Size: 500 × 250 pt[\s\S]*Reselect it/);
    assert.match(original.value, /No picture inserted/);
    for (const { value } of [local, original]) {
        for (const secret of [uploadedPng, 'data:image/', fileName]) assert.ok(!value.includes(secret));
    }

    recovery.close();
    word.click('object-cancel');
    assert.equal(byId('object-dialog').querySelector('[aria-controls="editor-recovery"]'), null);
    assert.equal(document.body.hasAttribute('data-word-recovery'), false);
    assert.equal(byId('object-apply').disabled, true);
});

test('read-only documents and protected structures expose no structural editing controls', async t => {
    const readOnly = await openWord(t, { canEdit: false, initialPicture: originalPicture });
    assert.equal(readOnly.byId('word-insert-picture').disabled, true);
    assert.equal(readOnly.byId('word-insert-table').disabled, true);
    assert.equal(readOnly.editor.querySelector('[data-word-cell]'), null);
    readOnly.editor.querySelector('img').click();
    assert.equal(readOnly.byId('object-dialog').open, false);
    const protectedTable = await openWord(t, { canEditStructure: false });
    assert.equal(protectedTable.byId('word-table-layout').disabled, true);
    protectedTable.editor.querySelector('[data-object-edit="text"]').click();
    assert.equal(protectedTable.byId('word-cell-layout').hidden, true);
});

test('switching out of Editing disables authoring and returning restores cell text and layout tools', async t => {
    const word = await openWord(t, { respond(body, revision) {
        if (!body.objectEdit) return {};
        const rows = structuredClone(table.rows);
        rows[1].cells[0].paragraphs[0].runs = [run(body.objectEdit.text)];
        return { layout: { ...revision.layout, blocks: [{}, { table: { ...table, rows } }, {}] } };
    } });
    const { editor, byId } = word;
    for (const mode of ['suggesting', 'viewing']) {
        word.selectCell(1, 2);
        assert.equal(byId('word-table-layout').disabled, false);
        word.input('review-mode', mode, 'change');
        assert.equal(word.document.body.dataset.mode, mode);
        for (const id of ['word-table-layout', 'word-insert-table', 'word-insert-picture', 'word-page-setup']) {
            assert.equal(byId(id).disabled, true, id);
        }
        assert.equal(editor.querySelector('[data-object-edit]'), null);
        assert.equal(editor.querySelector('[data-word-cell]'), null);
        word.input('review-mode', 'editing', 'change');
    }
    editor.querySelector('[data-table-paragraph="2"]').click();
    assert.equal(byId('word-cell-edit').hidden, false);
    word.input('word-cell-text', 'Updated cell text');
    word.click('word-cell-apply');
    await setImmediate();
    assert.deepEqual(word.requests, [{
        version: 'v1', token: 'token-1', objectEdit: { source: 1, tableParagraph: 2, text: 'Updated cell text' },
    }]);
    assert.equal(editor.querySelector('[data-table-paragraph="2"]').textContent, 'Updated cell text');
    word.click('word-table-layout');
    assert.equal(byId('object-title').textContent, 'Table layout');
    assert.equal(byId('word-table-context').textContent, 'Row 2, column 3');
});

test('object panels follow their triggers and protect dirty drafts without disabling body editing', async t => {
    const word = await openWord(t, { initialPicture: originalPicture });
    const { editor, byId, document, window, requests } = word;
    const panel = byId('object-dialog');
    const insert = byId('word-insert-table');
    const picture = editor.querySelector('[data-object-edit="picture"]');
    insert.getBoundingClientRect = () => new window.DOMRect(240, 40, 32, 32);
    picture.getBoundingClientRect = () => new window.DOMRect(100, 240, 160, 80);
    const escape = () => document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', {
        key: 'Escape', bubbles: true, cancelable: true,
    }));
    insert.click();
    assert.ok(panel.matches('dialog[data-editor-panel][open]'));
    assert.equal(panel.style.left, '240px');
    assert.equal(panel.style.top, '77px');
    editor.focus();
    assert.equal(document.activeElement, editor);
    assert.equal(panel.open, false);

    picture.click();
    assert.equal(panel.style.left, '265px');
    assert.equal(panel.style.top, '240px');
    escape();
    assert.equal(panel.open, false);
    assert.equal(document.activeElement, picture);
    picture.click();
    word.input('object-alt', 'Keep this description');
    editor.focus();
    assert.equal(panel.open, true);
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assert.equal(document.activeElement, editor);
    escape();
    assert.equal(panel.open, true);
    assert.equal(byId('object-alt').value, 'Keep this description');
    assert.equal(document.activeElement, byId('object-cancel'));
    word.click('object-cancel');

    const selected = word.selectCell(0, 0);
    selected.getBoundingClientRect = () => new window.DOMRect(90, 180, 130, 32);
    word.click('word-table-layout');
    assert.equal(panel.style.left, '90px');
    assert.equal(panel.style.top, '217px');
    tableAction(word, 'columnWidth').click();
    word.input('word-table-size', '52');
    editor.dispatchEvent(new window.Event('pointerdown', { bubbles: true }));
    assert.equal(panel.open, true);
    assert.equal(byId('word-table-size').value, '52');
    word.click('object-cancel');
    assert.equal(requests.length, 0);
});

function tabInCell({ byId, window }, options = {}) {
    const event = new window.KeyboardEvent('keydown', { key: 'Tab', bubbles: true, cancelable: true, ...options });
    byId('word-cell-text').dispatchEvent(event);
    return event.defaultPrevented;
}

test('Tab appends one row at the final simple cell and focuses its first inline editor', async t => {
    const initialTable = { columns: [1200, 1200], rows: [{ cells: [cell('A', 0), cell('B', 1)] }] };
    const word = await openWord(t, { initialTable, respond(body, revision) {
        revision.layout.blocks[1].table.rows.push({ cells: [cell('', 2), cell('', 3)] });
    } });
    const { editor, byId, requests, document } = word;
    editor.querySelector('[data-table-paragraph="0"]').click();
    assert.equal(tabInCell(word, { shiftKey: true }), false);
    assert.ok(tabInCell(word));
    assert.equal(byId('word-cell-text').value, 'B');
    assert.ok(tabInCell(word, { shiftKey: true }));
    assert.equal(byId('word-cell-text').value, 'A');
    assert.ok(tabInCell(word));
    assert.equal(requests.length, 0);
    assert.ok(tabInCell(word));
    tabInCell(word, { repeat: true });
    await setImmediate();
    assert.deepEqual(requests, [{
        token: 'token-1', version: 'v1', tableEdit: { source: 1, kind: 'insertRow', row: 1, column: 0 },
    }]);
    assert.equal(document.activeElement, byId('word-cell-text'));
    assert.equal(byId('word-cell-edit').previousElementSibling.dataset.tableParagraph, '2');
    assert.equal(byId('object-dialog').open, false);
});

test('Tab saves text before appending, retries only a rejected row and uses the latest revision', async t => {
    const initialTable = { columns: [1200], rows: [{ cells: [cell('Original', 0)] }] };
    let attempts = 0;
    const word = await openWord(t, { initialTable, respond(body, revision) {
        if (++attempts === 1 || attempts === 3) return Response.json({}, { status: 423 });
        if (body.objectEdit) revision.layout.blocks[1].table.rows[0].cells[0].paragraphs[0].runs = [run(body.objectEdit.text)];
        else revision.layout.blocks[1].table.rows.push({ cells: [cell('', 1)] });
    } });
    const { editor, requests, document, byId } = word;
    editor.querySelector('[data-table-paragraph="0"]').click();
    word.input('word-cell-text', 'Changed');
    for (const count of [1, 3]) {
        assert.ok(tabInCell(word));
        await setImmediate();
        assert.equal(requests.length, count);
        assert.equal(document.activeElement, byId('word-cell-text'));
        assert.equal(document.activeElement.value, 'Changed');
        assert.match(byId('word-cell-error').textContent, /locked/);
    }
    assert.ok(tabInCell(word));
    await setImmediate();
    assert.deepEqual(requests[0].objectEdit, { source: 1, tableParagraph: 0, text: 'Changed' });
    assert.deepEqual(requests[1], requests[0]);
    assert.deepEqual(requests[2], {
        token: 'token-3', version: 'v3', tableEdit: { source: 1, kind: 'insertRow', row: 1, column: 0 },
    });
    assert.deepEqual(requests[3], requests[2]);
    assert.equal(byId('word-cell-edit').previousElementSibling.dataset.tableParagraph, '1');
});

test('final Tab stays native for merged, nested and structurally protected tables', async t => {
    const nested = cell('Outer', 0);
    nested.nestedTables = [{ beforeParagraph: 0, table: { tableIndex: 1, columns: [1200],
        rows: [{ cells: [cell('Nested', 1)] }] } }];
    for (const [options, ordinal] of [
        [{}, 2],
        [{ initialTable: { columns: [1200], rows: [{ cells: [nested] }] } }, 0],
        [{ initialTable: { columns: [1200], rows: [{ cells: [cell('Final', 0)] }] }, canEditStructure: false }, 0],
    ]) {
        const word = await openWord(t, options);
        word.editor.querySelector(`[data-table-paragraph="${ordinal}"]`).click();
        assert.equal(tabInCell(word), false);
        assert.equal(word.requests.length, 0);
    }
});

async function openRichTable(t, { runs = [run('Sample')], ...options } = {}) {
    const initialTable = structuredClone(table);
    const paragraph = initialTable.rows[0].cells[0].paragraphs[0];
    Object.assign(paragraph, { runs, canEditRuns: true });
    const word = await openWord(t, { initialTable, ...options });
    const { editor, window, document, byId } = word;
    window.scrollBy = () => {};
    const press = (key, options = {}) => !document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', {
        key, bubbles: true, cancelable: true, ...options,
    }));
    const target = editor.querySelector('[data-table-paragraph="0"]');
    target.focus();
    press('Enter');
    const rich = byId('word-cell-rich');
    const mark = name => document.querySelector(`[data-mark="${name}"]`);
    function paste(text) {
        const event = new window.Event('paste', { bubbles: true, cancelable: true });
        event.clipboardData = { getData: type => type === 'text/plain' ? text :
            '<a href="https://invalid.test"><b data-paste-size="60">Injected</b></a>' };
        assert.equal(rich.dispatchEvent(event), false);
    }
    return { ...word, press, rich, mark, paste, target };
}

test('rich table formatting splits source runs, keeps typography and uses a separate undo history', async t => {
    const first = { text: 'First', sourceRun: 3, italic: true, color: '#123456', size: 14, font: 'Calibri',
        verticalAlign: 'superscript', highlight: 'yellow' };
    const second = { text: 'Second', sourceRun: 6, underline: true };
    const { document, byId, requests, rich, press, mark, window, editor } = await openRichTable(t, { runs: [first, second],
        respond({ objectEdit }, revision) {
            revision.layout.blocks[1].table.rows[0].cells[0].paragraphs[0].runs = objectEdit.runs;
        },
    });
    assert.equal(document.activeElement, rich);
    assert.equal(rich.getAttribute('contenteditable'), 'true');
    assert.equal(editor.getAttribute('contenteditable'), 'false');
    assert.equal(byId('word-cell-text').hidden, true);
    assert.equal(byId('word-link').disabled, true);
    assert.equal(document.getSelection().toString(), 'FirstSecond');
    assert.equal(mark('italic').getAttribute('aria-pressed'), 'mixed');
    const text = rich.querySelector('sup span').firstChild;
    document.getSelection().setBaseAndExtent(text, 1, text, 4);
    document.dispatchEvent(new window.Event('selectionchange'));
    mark('bold').click();
    assert.equal(rich.querySelector('strong').textContent, 'irs');
    assert.equal(mark('bold').getAttribute('aria-pressed'), 'true');
    assert.equal(byId('word-cell-apply').disabled, false);
    assert.equal(byId('save-status').dataset.state, 'dirty');
    byId('undo').click();
    assert.equal(rich.querySelector('strong'), null);
    assert.equal(byId('word-cell-apply').disabled, true);
    assert.ok(press('z', { metaKey: true, shiftKey: true }));
    assert.equal(rich.querySelector('strong').textContent, 'irs');
    assert.ok(press('F10', { altKey: true }));
    assert.equal(document.activeElement, byId('word-cell-apply'));
    assert.ok(press('F10', { altKey: true }));
    assert.equal(document.activeElement, rich);
    assert.equal(document.getSelection().toString(), 'irs');
    assert.ok(press('Tab'));
    await setImmediate();
    const defaults = { bold: false, italic: false, strike: false, underline: false, color: null, font: null, size: null };
    assert.deepEqual(requests[0].objectEdit, { source: 1, tableParagraph: 0, runs: [
        { ...defaults, ...first, text: 'F' }, { ...defaults, ...first, text: 'irs', bold: true },
        { ...defaults, ...first, text: 't' }, { ...defaults, ...second },
    ] });
    assert.equal(byId('word-cell-rich'), null);
    assert.equal(document.activeElement, byId('word-cell-text'));
    assert.equal(byId('word-cell-text').hidden, false);
    assert.ok(press('Tab', { shiftKey: true }));
    assert.equal(document.activeElement, byId('word-cell-rich'));
    assert.equal(document.activeElement.querySelector('strong').textContent, 'irs');
    assert.ok(press('Escape', { keyCode: 27 }));
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assert.equal(requests.length, 1);
});

test('rich table paste uses destination marks, accepts soft breaks and rejects overlong replacements', async t => {
    const { rich, requests, paste, press, byId, window } = await openRichTable(t, { runs: [] });
    assert.ok(press('b', { ctrlKey: true }));
    assert.ok(press('i', { ctrlKey: true }));
    assert.ok(press('u', { metaKey: true }));
    assert.ok(press('X', { ctrlKey: true, shiftKey: true }));
    paste('A\r\nB');
    assert.equal(rich.querySelector('strong em u s').textContent, 'A\nB');
    assert.equal(rich.querySelector('a'), null);
    assert.equal(rich.children.length, 1);
    assert.ok(press('Enter', { keyCode: 13, shiftKey: true }));
    paste('Last');
    assert.equal(rich.textContent, 'A\nB\nLast');
    press('Enter', { isComposing: true });
    assert.equal(requests.length, 0);
    press('a', { ctrlKey: true });
    paste('Bad\x00text');
    assert.match(byId('word-cell-error').textContent, /characters Word cannot save/);
    assert.equal(rich.textContent, 'A\nB\nLast');
    paste('x'.repeat(32769));
    assert.match(byId('word-cell-error').textContent, /32,768/);
    assert.equal(rich.textContent, 'A\nB\nLast');
    paste('x'.repeat(32768));
    assert.equal(rich.textContent.length, 32768);
    assert.equal(byId('word-cell-error').textContent, '');
    rich.querySelector('s').firstChild.appendData('x');
    rich.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType: 'insertText', data: 'x' }));
    await setImmediate();
    assert.equal(rich.textContent.length, 32768);
    assert.match(byId('word-cell-error').textContent, /32,768/);
    rich.dispatchEvent(new window.InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'historyUndo' }));
    assert.equal(rich.textContent, 'A\nB\nLast');
    assert.ok(press('Enter', { keyCode: 13 }));
    await setImmediate();
    assert.deepEqual(requests[0].objectEdit.runs, [{ text: 'A\nB\nLast', bold: true, italic: true, strike: true,
        underline: true, size: null, color: null, font: null, sourceRun: null }]);
});

test('rich table conflict keeps the formatted draft available for recovery and blocks edits', async t => {
    const { document, byId, mark, rich, press, paste, requests, target } = await openRichTable(t, {
        respond: () => Response.json({}, { status: 409 }),
    });
    paste('Unsaved');
    press('a', { ctrlKey: true });
    mark('strike').click();
    press('Enter');
    assert.equal(rich.getAttribute('contenteditable'), 'false');
    await setImmediate();
    assert.equal(document.activeElement, rich);
    assert.equal(mark('bold').disabled, true);
    assert.equal(byId('undo').disabled, true);
    assert.equal(byId('word-cell-apply').disabled, true);
    assert.equal(rich.getAttribute('aria-readonly'), 'true');
    paste('Blocked');
    press('b', { ctrlKey: true });
    assert.equal(rich.querySelector('s').textContent, 'Unsaved');
    assert.equal(rich.querySelector('strong'), null);
    document.querySelector('[aria-controls="editor-recovery"]').click();
    const dialog = byId('editor-recovery');
    const [local, original] = dialog.querySelectorAll('textarea');
    assert.match(local.value, /Table paragraph 1\nUnsaved\n  strike: "Unsaved"/);
    assert.match(original.value, /Table paragraph 1\nSample/);
    dialog.close();
    rich.focus();
    press('Escape');
    assert.equal(byId('word-cell-rich'), null);
    assert.equal(target.textContent, 'Sample');
    assert.equal(requests.length, 1);
});

test('rich table click places a caret, native typing preserves the run, and a lock allows retry', async t => {
    let attempts = 0;
    const word = await openRichTable(t, { runs: [{ ...run('Sample'), color: '#334455', bold: true }],
        respond: () => !attempts++ ? Response.json({}, { status: 423 }) : undefined });
    const { editor, byId, document, window, press, target, requests } = word;
    press('Escape');
    document.elementFromPoint = () => byId('word-cell-rich').querySelector('strong span span');
    document.caretPositionFromPoint = () => ({ offsetNode: document.elementFromPoint().firstChild, offset: 3 });
    target.dispatchEvent(new window.MouseEvent('click', { bubbles: true, detail: 1 }));
    const rich = byId('word-cell-rich');
    assert.equal(document.activeElement, rich);
    assert.equal(document.getSelection().anchorOffset, 3);
    const text = document.getSelection().anchorNode;
    text.insertData(3, 'X');
    document.getSelection().collapse(text, 4);
    rich.dispatchEvent(new window.InputEvent('input', { bubbles: true, data: 'X', inputType: 'insertText' }));
    await setImmediate();
    assert.equal(rich.textContent, 'SamXple');
    assert.equal(byId('word-cell-apply').disabled, false);
    editor.firstElementChild.click();
    assert.equal(document.activeElement, rich);
    press('Tab');
    await setImmediate();
    assert.equal(document.activeElement, rich);
    assert.equal(rich.getAttribute('contenteditable'), 'true');
    assert.match(byId('word-cell-error').textContent, /locked/);
    assert.equal(document.getSelection().anchorOffset, 4);
    assert.deepEqual(requests[0].objectEdit.runs, [{ text: 'SamXple', bold: true, italic: false, strike: false,
        underline: false, color: '#334455', size: null, font: null, sourceRun: 0 }]);
    press('s', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual(requests[1], requests[0]);
    assert.equal(byId('word-cell-rich'), null);
});

test('rich table flags never grant editing for a read-only document or a hyperlink', async t => {
    for (const options of [{ canEdit: false }, { canWrite: false }, { runs: [{ ...run('Link'), link: 'https://example.test' }] }]) {
        const initialTable = structuredClone(table);
        Object.assign(initialTable.rows[0].cells[0].paragraphs[0], { canEditRuns: true, runs: options.runs ?? [run('Sample')] });
        const { editor, byId, requests } = await openWord(t, { initialTable, ...options });
        editor.querySelector('table td p').click();
        assert.equal(byId('word-cell-edit').hidden, true);
        assert.equal(byId('word-cell-rich'), null);
        assert.equal(requests.length, 0);
    }
});

function noteDocument() {
    return {
        paragraphs: [paragraph(0, 'A😀B'), paragraph(1, 'Notes', true)],
        layout: { blocks: [{ canInsertNote: true }, { footnotes: [
            { kind: 'footnote', id: 7, number: '1', offset: 2, text: 'Source', canEdit: true },
            { kind: 'endnote', id: 7, number: 'i', offset: 3, text: 'Appendix', canEdit: true },
        ] }] },
    };
}

function noteKey({ window, document }, key, options) {
    const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...options });
    document.activeElement.dispatchEvent(event);
    return event.defaultPrevented;
}

test('Word shows a generic editable marker when a native note number cannot be displayed', async t => {
    const content = noteDocument();
    const [footnote, endnote] = content.layout.blocks[1].footnotes;
    footnote.number = null;
    endnote.number = 'v';
    const word = await openWord(t, { content });
    const marker = word.editor.querySelector('sup[data-word-note="footnote"]');
    assert.equal(marker.textContent, '*');
    assert.equal(marker.getAttribute('aria-label'), 'Footnote');
    assert.deepEqual([...word.editor.querySelectorAll('.word-footnote')].map(node => node.textContent),
        ['* Source', 'Endnote v. Appendix']);
    marker.focus();
    noteKey(word, 'Enter');
    assert.equal(word.byId('word-note-label').textContent, 'Footnote');
    assert.equal(word.byId('word-note-text').value, 'Source');
});

test('Note menu and palette insert at UTF-16 carets without modifying body text or intercepting native undo', async t => {
    const word = await openWord(t, { content: noteDocument() });
    const { editor, byId, document, window, requests } = word;
    editor.focus();
    const body = editor.firstElementChild;
    document.getSelection().collapse(body.querySelector('span').firstChild, 3);
    document.dispatchEvent(new window.Event('selectionchange'));
    const commands = wordCommands(word).items.filter(item => item.id === 'word-insert-footnote' || item.id === 'word-insert-endnote');
    assert.deepEqual(Array.from(commands, c => c.label), ['Insert footnote', 'Insert endnote']);
    word.click('word-note');
    const choices = byId('word-note-menu').querySelectorAll('[role=menuitem]');
    assert.deepEqual(Array.from(choices, button => button.getAttribute('aria-keyshortcuts')), ['Control+Alt+F', 'Control+Alt+D']);
    choices[1].click();
    const input = byId('word-note-text');
    assert.equal(document.activeElement, input);
    assert.ok(body.contains(input));
    assert.equal(byId('word-note-delete').hidden, true);
    assert.equal(byId('object-dialog').open, false);
    assert.equal(byId('word-note').disabled, true);
    assert.equal(noteKey(word, 'z', { ctrlKey: true }), false);
    const undo = new window.InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'historyUndo' });
    input.dispatchEvent(undo);
    assert.equal(undo.defaultPrevented, false);
    word.input(input.id, 'Draft');
    noteKey(word, 'Escape');
    assert.equal(input.closest('.ProseMirror'), null);
    assert.equal(body.textContent, 'A😀B');
    assert.deepEqual(requests, []);
    commands[0].run();
    word.input(input.id, 'Reference');
    noteKey(word, 'Enter');
    await setImmediate();
    assert.deepEqual(requests[0]?.referenceEdit, { kind: 'insertFootnote', source: 0, offset: 3, text: 'Reference' });
});

test('Note shortcuts and single-line validation respect composition and the 1,024 UTF-16 limit', async t => {
    const word = await openWord(t, { content: noteDocument() });
    const { editor, byId, requests } = word;
    editor.focus();
    for (const key of ['f', 'd']) {
        assert.equal(noteKey(word, key, { ctrlKey: true, altKey: true }), true);
        assert.equal(byId('word-note-label').textContent, key === 'f' ? 'Footnote' : 'Endnote');
        if (key === 'f') noteKey(word, 'Escape');
    }
    for (const text of [' ', 'a\tb', 'a\u2028b', '😀'.repeat(512) + 'x']) {
        word.input('word-note-text', text);
        noteKey(word, 'Enter');
        assert.equal(byId('word-note-text').getAttribute('aria-invalid'), 'true');
        assert.equal(requests.length, 0);
    }
    const text = '😀'.repeat(512);
    word.input('word-note-text', text);
    noteKey(word, 'Enter', { isComposing: true });
    assert.equal(requests.length, 0);
    noteKey(word, 'Enter');
    await setImmediate();
    assert.deepEqual(requests[0]?.referenceEdit, { kind: 'insertEndnote', source: 0, offset: 0, text });
});

test('Note markers and text edit in place, distinguish equal IDs across kinds, delete and undo', async t => {
    const word = await openWord(t, { content: noteDocument(), respond({ referenceEdit }) {
        const updated = noteDocument();
        const notes = updated.layout.blocks[1].footnotes;
        if (referenceEdit?.kind === 'editEndnote') notes[1].text = referenceEdit.text;
        if (referenceEdit?.kind === 'deleteFootnote') notes.shift();
        return { ...updated, history: 'previous' };
    } });
    const { editor, document, byId, requests } = word;
    const marker = editor.querySelector('sup[data-word-note="endnote"]');
    assert.equal(marker.getAttribute('aria-label'), 'Endnote i');
    marker.focus();
    noteKey(word, 'Enter');
    const input = byId('word-note-text');
    assert.equal(document.activeElement, input);
    assert.ok(editor.querySelector('.word-footnote[data-word-note="endnote"]').contains(input));
    assert.equal(input.value, 'Appendix');
    word.input(input.id, 'Details');
    assert.equal(byId('word-note-delete').disabled, true);
    noteKey(word, 'Enter');
    await setImmediate();
    assert.deepEqual(requests[0]?.referenceEdit, { kind: 'editEndnote', source: 1, noteId: 7, text: 'Details' });
    assert.equal(document.activeElement, editor.querySelector('.word-footnote[data-word-note="endnote"]'));
    editor.querySelector('.word-footnote[data-word-note="footnote"]').click();
    assert.equal(input.value, 'Source');
    word.click('word-note-delete');
    await setImmediate();
    assert.deepEqual(requests[1]?.referenceEdit, { kind: 'deleteFootnote', source: 1, noteId: 7 });
    assert.equal(editor.querySelectorAll('.word-footnote').length, 1);
    word.click('undo');
    await setImmediate();
    assert.equal(requests[2]?.restore, 'previous');
    assert.equal(editor.querySelectorAll('.word-footnote').length, 2);
});

test('Note edits flush typing and recheck remapped sources, note snapshots and permissions', async t => {
    for (const change of ['moved', 'stale', 'readOnly']) {
        const word = await openWord(t, { content: noteDocument(), respond({ paragraphs }, revision) {
            if (!paragraphs) return;
            const blocks = paragraphs.map(({ source }) => structuredClone(revision.layout.blocks[source] ?? {}));
            if (change === 'stale') blocks[2].footnotes[0].text = 'Changed';
            return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })),
                layout: { blocks }, canWrite: change !== 'readOnly' };
        } });
        await insertParagraph(word);
        word.editor.querySelector('sup').click();
        word.input('word-note-text', 'Updated');
        noteKey(word, 'Enter');
        await setImmediate();
        assert.ok(word.requests[0]?.paragraphs);
        if (change === 'moved') {
            assert.deepEqual(word.requests[1], { token: 'token-2', version: 'v2',
                referenceEdit: { kind: 'editFootnote', source: 2, noteId: 7, text: 'Updated' } });
        } else {
            assert.equal(word.requests.length, 1);
            assert.equal(word.byId('word-note-text').readOnly, true);
            assert.equal(word.byId('word-note-text').value, 'Updated');
            assert.ok(word.editor.contains(word.byId('word-note-text')));
            assert.match(word.byId('word-note-error').textContent, /no longer editable/);
        }
    }
});

test('Notes stay readable without editing permission and preserve a draft on lock and conflict', async t => {
    for (const options of [{ canEdit: false }, { canWrite: false }, { trackChanges: true }]) {
        const word = await openWord(t, { content: { ...noteDocument(), ...options } });
        assert.equal(word.byId('word-note').disabled, true);
        assert.equal(word.editor.querySelector('[data-word-note]'), null);
        assert.match(word.editor.querySelector('.word-footnote').textContent, /Source/);
    }
    const word = await openWord(t, { content: noteDocument(),
        respond: () => new Response(null, { status: word.requests.length === 1 ? 423 : 409 }) });
    word.editor.querySelector('.word-footnote').click();
    word.input('word-note-text', 'Draft note');
    word.byId('word-note-text').blur();
    await setImmediate();
    assert.match(word.byId('word-note-error').textContent, /locked/);
    noteKey(word, 'Enter');
    await setImmediate();
    assert.equal(word.byId('word-note-text').readOnly, true);
    word.document.querySelector('.editor-recovery-action button').click();
    const [local, original] = word.byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Footnote 1\nDraft note/);
    assert.match(original.value, /Footnote 1\nSource/);
});

test('Note insertion in a newly split paragraph waits for its saved source and capabilities', async t => {
    for (const canInsertNote of [true, false]) {
        const word = await openWord(t, { content: noteDocument(), respond({ paragraphs }, revision) {
            if (!paragraphs) return;
            const blocks = paragraphs.map(({ source }) => revision.layout.blocks[source] ?? { canInsertNote });
            return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { blocks } };
        } });
        const { editor, byId, requests, document, window } = word;
        editor.focus();
        document.getSelection().collapse(editor.querySelector('span').firstChild, 1);
        document.dispatchEvent(new window.Event('selectionchange'));
        await insertParagraph(word);
        assert.equal(byId('word-note').disabled, false);
        noteKey(word, 'd', { ctrlKey: true, altKey: true });
        assert.ok(editor.children[1].contains(byId('word-note-text')));
        word.input('word-note-text', 'New note');
        word.click('word-note-apply');
        await setImmediate();
        assert.equal(requests[0].paragraphs[1].source, null);
        assert.equal(requests[0].paragraphs[1].runs.map(run => run.text).join(''), '😀B');
        if (canInsertNote) {
            assert.deepEqual(requests[1], { token: 'token-2', version: 'v2',
                referenceEdit: { kind: 'insertEndnote', source: 1, offset: 0, text: 'New note' } });
        } else {
            assert.equal(requests.length, 1);
            assert.equal(byId('word-note-text').value, 'New note');
            assert.equal(byId('word-note-text').readOnly, true);
            assert.match(byId('word-note-error').textContent, /no longer editable/);
            word.click('word-note-cancel');
            assert.equal(byId('word-note').disabled, true);
        }
    }
});

test('Note commands reject protected targets and unavailable notes without using a previous body caret', async t => {
    const content = noteDocument();
    content.layout.blocks[1].footnotes[0].canEdit = false;
    const word = await openWord(t, { content });
    const { editor, byId, requests } = word;
    editor.focus();
    const command = wordCommands(word).items.find(item => item.id === 'word-insert-footnote');
    assert.equal(command.disabled, false);
    editor.lastElementChild.focus();
    assert.equal(byId('word-note').disabled, true);
    command.run();
    editor.querySelector('sup').click();
    assert.equal(byId('word-note-edit').hidden, true);
    editor.querySelector('sup[data-word-note="endnote"]').click();
    word.click('word-note-delete');
    await setImmediate();
    assert.deepEqual(requests[0]?.referenceEdit, { kind: 'deleteEndnote', source: 1, noteId: 7 });
});

function editableNotes() {
    const content = noteDocument();
    content.paragraphs[1].readOnly = false;
    content.paragraphs[1].noteAnchors = content.layout.blocks[1].footnotes.map(({ kind, id, offset }) => ({ kind, id, offset }));
    content.layout.blocks[1].canInsertNote = true;
    return content;
}

test('Note paragraphs reject unsupported link and comment drafts before accepting input', async t => {
    const word = await openWord(t, { content: { ...editableNotes(), canReview: true } });
    const { editor, document, window, byId, requests } = word;
    editor.focus();
    const select = block => {
        document.getSelection().collapse(block.querySelector('span').firstChild, 1);
        document.dispatchEvent(new window.Event('selectionchange'));
    };
    select(editor.lastElementChild);
    assert.equal(byId('word-link').disabled, true);
    word.click('add-comment');
    assert.match(byId('notice-text').textContent, /comment.*without footnotes/);
    assert.ok(byId('review-form').hidden);
    select(editor.firstElementChild);
    assert.equal(byId('word-link').disabled, false);
    word.click('add-comment');
    assert.equal(byId('review-form').hidden, false);
    assert.deepEqual(requests, []);
});

test('A note on editable text survives a split, moves to the new source and retains its draft on conflict', async t => {
    const word = await openWord(t, { content: editableNotes(), respond({ paragraphs }, revision) {
        if (!paragraphs) return new Response(null, { status: 409 });
        const blocks = paragraphs.map(paragraph => ({
            canInsertNote: true,
            footnotes: paragraph.noteAnchors?.map(anchor => ({
                ...revision.layout.blocks[1].footnotes.find(note => note.kind === anchor.kind), ...anchor,
            })),
        }));
        return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { blocks } };
    } });
    const { editor, document, window, byId, requests } = word;
    editor.focus();
    document.getSelection().collapse(editor.lastElementChild.querySelector('span').firstChild, 1);
    document.dispatchEvent(new window.Event('selectionchange'));
    await insertParagraph(word);
    const marker = editor.lastElementChild.querySelector('sup[data-word-note="endnote"]');
    marker.click();
    const input = byId('word-note-text');
    assert.equal(document.activeElement, input);
    word.input(input.id, 'Moved note');
    noteKey(word, 'Enter');
    await setImmediate();
    assert.equal(requests[0].paragraphs[2].noteAnchors[1].offset, 2);
    assert.deepEqual(requests[1]?.referenceEdit, { kind: 'editEndnote', source: 2, noteId: 7, text: 'Moved note' });
    assert.equal(input.readOnly, true);
    assert.equal(input.value, 'Moved note');
    assert.ok(editor.lastElementChild.contains(input));
    noteKey(word, 'Escape');
    assert.equal(input.closest('.ProseMirror'), null);
    assert.match(editor.lastElementChild.textContent, /Appendix/);
});
