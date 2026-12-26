import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

export const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
export const markup = (await readFile(new URL('Word.html', assets), 'utf8'))
    .replaceAll('{{apiUrl}}', '/word')
    .replaceAll('{{libraryUrl}}', '/library');
export const sessionScript = await readAsset('editor-session.js');
export const menuScript = await readFile(new URL('editor-menu.js', assets), 'utf8');
export const toolbarScript = await readFile(new URL('editor-toolbar.js', assets), 'utf8');
const { outputFiles: [script] } = await build({
    entryPoints: [fileURLToPath(new URL('word.js', assets))],
    bundle: true,
    format: 'iife',
    write: false,
});

export const run = text => ({ text, sourceRun: 0 });
export const paragraph = (source, text, readOnly = false) => ({
    source, runs: [run(text)], style: 'normal', align: 'left', readOnly,
});
export const cell = (text, tableParagraph, rowSpan = 1, colSpan = 1) => ({
    rowSpan, colSpan, paragraphs: [{
        style: 'normal', align: 'left', offset: 0, tableParagraph, runs: [run(text)], canEditText: true,
    }],
});
export const table = {
    canEditStructure: true, columns: [1200, 1440, 1440], rows: [
        { cells: [cell('Merged', 0, 2, 2), cell('Top right', 1)] },
        { heightTwips: 600, cells: [cell('Bottom right', 2)] },
    ],
};
export const uploadedPng = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9WlGq6sAAAAASUVORK5CYII=';
export const originalPicture = {
    canEdit: true, width: 120, height: 60, alt: 'Original picture', align: 'left',
    dataUrl: 'data:image/png;base64,AA==',
};

export async function openWord(t, {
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

export function reviewLocalObjectEdits({ byId }) {
    byId('object-dialog').querySelector('[aria-controls="editor-recovery"]').click();
    const dialog = byId('editor-recovery');
    assert.equal(dialog.open, true);
    return dialog;
}

export function menuItem({ byId }, name) {
    const item = [...byId('word-object-menu').querySelectorAll('[role="menuitem"]')]
        .find(button => button.getAttribute('aria-label') === name);
    assert.ok(item, `Missing menu item: ${name}`);
    return item;
}

export function tableAction({ document }, action) {
    return document.querySelector(`[data-table-action="${action}"]`);
}

export function rightClick({ window }, target) {
    const event = new window.MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 100, clientY: 100 });
    target.dispatchEvent(event);
    return event.defaultPrevented;
}

export function tablePointer({ window }, target, type, clientX, clientY) {
    const event = new window.MouseEvent(type, { bubbles: true, cancelable: true, clientX, clientY, detail: 1 });
    Object.defineProperty(event, 'pointerId', { value: 1 });
    target.dispatchEvent(event);
    return event.defaultPrevented;
}

export async function insertParagraph({ editor, window, byId }) {
    editor.focus();
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    await setImmediate();
    assert.equal(byId('save-status').dataset.state, 'dirty');
}

export function wordCommands({ window, document }) {
    const detail = { items: [], suggested: [], origin: document.activeElement };
    document.dispatchEvent(new window.CustomEvent('editorcommands', { detail }));
    return detail;
}
