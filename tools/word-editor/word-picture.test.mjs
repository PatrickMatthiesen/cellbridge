import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const markup = (await readFile(new URL('Word.html', assets), 'utf8')).replaceAll('{{apiUrl}}', '/word');
const session = await readAsset('editor-session.js');
const { outputFiles: [editorScript] } = await build({
    entryPoints: [fileURLToPath(new URL('word.js', assets))], bundle: true, format: 'iife', write: false,
});

async function openPicture(t, { properties, table = false, canWrite = true, status } = {}) {
    const { window } = new JSDOM(markup, { url: 'https://cellbridge.test/edit', runScripts: 'outside-only' });
    closeAfterTest(t, window);
    const { document } = window;
    const byId = id => document.getElementById(id);
    const picture = {
        width: 120, height: 60, alt: 'Depot entrance', name: 'Photo 1', align: 'left', alignment: 'left',
        dataUrl: 'data:image/png;base64,AA==', canEdit: true, canEditName: true, canEditAlignment: true,
        canDelete: true, ...properties,
    };
    const cell = { rowSpan: 1, colSpan: 1, paragraphs: [
        { picture, tableParagraph: 0, style: 'normal', align: 'left', offset: 0, runs: [] },
    ] };
    const block = table ? { table: { columns: [2400], rows: [{ cells: [cell] }] } } : { picture };
    const paragraph = (source, text, readOnly) => ({
        source, style: 'normal', align: 'left', runs: [{ text, sourceRun: 0 }], readOnly,
    });
    const data = {
        name: 'Handover.docx', canEdit: true, canWrite, version: 'v1', csrfToken: 'token',
        paragraphs: [paragraph(0, 'First', false), paragraph(1, '', true)], layout: { blocks: [{}, block] },
    };
    const requests = [];
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.ResizeObserver = class { observe() {} };
    window.HTMLDialogElement.prototype.showModal ??= function () { this.open = true; };
    window.TextEncoder = TextEncoder;
    window.Range.prototype.getBoundingClientRect = () => new window.DOMRect();
    window.Range.prototype.getClientRects = () => [];
    window.fetch = async (url, options) => {
        assert.equal(url, '/word');
        if (!options.method) return Response.json(data);
        const body = JSON.parse(options.body);
        requests.push(body);
        if (status) return new Response(null, { status });
        const saved = { ...data, version: 'v' + (requests.length + 1), history: 'proof-' + requests.length };
        if (body.objectEdit?.delete) {
            saved.paragraphs = [data.paragraphs[0], paragraph(1, '', false)];
            saved.layout = { blocks: [{}, {}] };
        } else if (body.objectEdit) Object.assign(picture, body.objectEdit);
        return Response.json(saved);
    };
    window.eval(session);
    window.eval(editorScript.text);
    await setImmediate();
    const editor = document.querySelector('.ProseMirror');
    assert.ok(editor, byId('notice-text').textContent);
    return {
        window, document, editor, requests, byId,
        image: () => editor.querySelector('img'),
        input(id, value) {
            byId(id).value = value;
            byId(id).dispatchEvent(new window.Event('input', { bubbles: true }));
        },
        async apply() {
            byId('object-apply').click();
            await setImmediate();
        },
    };
}

test('picture properties open from the keyboard, preview alignment and save only changed fields', async t => {
    const { window, document, byId, image, input, apply, requests } = await openPicture(t);
    image().focus();
    image().dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    assert.ok(byId('object-dialog').matches('[data-editor-panel][open]'));
    assertSameNode(document.activeElement, byId('object-name'));
    assert.equal(byId('object-name').value, 'Photo 1');
    assert.equal(byId('object-alignment').value, 'left');
    assert.equal(byId('object-apply').disabled, true);
    input('object-name', 'Front & side');
    input('object-alignment', 'center');
    assert.equal(byId('word-picture-preview').dataset.align, 'center');
    assert.equal(image().closest('[data-align]').dataset.align, 'left');
    await apply();
    assert.deepEqual(requests, [{ version: 'v1', objectEdit: { source: 1, name: 'Front & side', alignment: 'center' } }]);
    assertSameNode(document.activeElement, image());
    assert.equal(image().alt, 'Depot entrance');
    assert.equal(image().getAttribute('aria-description'), 'Front & side');
    assert.equal(image().closest('[data-align]').dataset.align, 'center');
});

test('invalid names and alignments stay local and a valid 256 character name can be saved', async t => {
    const { document, byId, image, input, apply, requests } = await openPicture(t);
    image().click();
    for (const name of ['', '   ', 'x'.repeat(257), 'invalid\x01', '\ud800']) {
        input('object-name', name);
        await apply();
        assertSameNode(document.activeElement, byId('object-name'));
        assert.match(byId('object-error').textContent, /picture name/);
    }
    const name = 'x'.repeat(254) + '🏠';
    input('object-name', name);
    input('object-alignment', 'justify');
    await apply();
    assertSameNode(document.activeElement, byId('object-alignment'));
    assert.equal(requests.length, 0);
    input('object-alignment', 'left');
    await apply();
    assert.deepEqual(requests[0].objectEdit, { source: 1, name });
});

test('table pictures retain their ordinal and cannot be removed even if marked deletable', async t => {
    const { byId, image, input, apply, requests } = await openPicture(t, { table: true, properties: { name: '' } });
    image().click();
    assert.equal(byId('word-picture-remove').hidden, true);
    byId('word-picture-remove').click();
    byId('word-picture-confirm').click();
    input('object-alignment', 'right');
    await apply();
    assert.deepEqual(requests, [{ version: 'v1', objectEdit: { source: 1, tableParagraph: 0, alignment: 'right' } }]);
});

test('unsupported properties stay unavailable while legacy alt edits still work', async t => {
    const { byId, image, input, apply, requests } = await openPicture(t, {
        properties: { canEditName: false, canEditAlignment: false, canDelete: false },
    });
    image().click();
    assert.equal(byId('word-picture-remove').hidden, true);
    for (const id of ['object-name', 'object-alignment']) {
        assert.equal(byId(id).disabled, true);
        input(id, 'right');
    }
    assert.equal(byId('object-apply').disabled, true);
    input('object-alt', 'New description');
    await apply();
    assert.deepEqual(requests[0].objectEdit, { source: 1, alt: 'New description' });
    const locked = await openPicture(t, { canWrite: false });
    assert.equal(locked.image().hasAttribute('data-object-edit'), false);
});

test('only explicit confirmation removes a body picture and undo restores it', async t => {
    const { window, document, byId, image, requests } = await openPicture(t);
    image().click();
    byId('word-picture-remove').click();
    assertSameNode(document.activeElement, byId('object-cancel'));
    assert.equal(byId('word-picture-question').hidden, false);
    byId('object-form').dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true }));
    byId('object-cancel').click();
    assertSameNode(document.activeElement, image());
    image().click();
    assert.equal(byId('word-picture-confirm').hidden, true);
    assert.equal(requests.length, 0);
    byId('word-picture-remove').click();
    byId('word-picture-confirm').click();
    byId('word-picture-confirm').click();
    await setImmediate();
    assert.deepEqual(requests, [{ version: 'v1', objectEdit: { source: 1, delete: true } }]);
    assert.equal(byId('object-dialog').open, false);
    assertNoNode(image());
    assert.equal(byId('object-edit-status').textContent, 'Picture removed.');
    byId('undo').click();
    await setImmediate();
    assert.equal(requests[1].restore, 'proof-1');
    assert.ok(image());
});

test('picture changes disarm removal and survive outside focus and a save conflict', async t => {
    const { byId, image, editor, input, apply, requests } = await openPicture(t, { status: 409 });
    image().click();
    byId('word-picture-remove').click();
    input('object-name', 'Keep my draft');
    input('object-alignment', 'right');
    assert.equal(byId('word-picture-confirm').hidden, true);
    assert.equal(byId('word-picture-remove').disabled, true);
    byId('word-picture-confirm').click();
    editor.focus();
    assert.equal(byId('object-dialog').open, true);
    assert.equal(requests.length, 0);
    await apply();
    assert.equal(byId('object-name').value, 'Keep my draft');
    assert.equal(byId('object-apply').disabled, true);
    byId('object-dialog').querySelector('[aria-controls="editor-recovery"]').click();
    assert.equal(byId('editor-recovery').open, true);
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Name: Keep my draft\nAlignment: right/);
    assert.match(original.value, /Name: Photo 1\nAlignment: left/);
});

test('a pending replacement prevents removal until the file selection is reset', async t => {
    const { byId, window, image, requests } = await openPicture(t);
    image().click();
    const picker = byId('word-picture-file');
    Object.defineProperty(picker, 'files', { value: [new window.File(['contents'], 'file.png')] });
    picker.dispatchEvent(new window.Event('change', { bubbles: true }));
    assert.equal(byId('word-picture-remove').disabled, true);
    byId('word-picture-remove').click();
    assert.equal(byId('word-picture-confirm').hidden, true);
    byId('word-picture-reset').click();
    assert.equal(byId('word-picture-remove').disabled, false);
    assert.equal(requests.length, 0);
});

test('a locked document keeps the original picture and requires another removal confirmation', async t => {
    const { byId, image, requests } = await openPicture(t, { status: 423 });
    image().click();
    byId('word-picture-remove').click();
    byId('word-picture-confirm').click();
    await setImmediate();
    assert.equal(byId('object-dialog').open, true);
    assert.match(byId('object-error').textContent, /locked/);
    assert.ok(image());
    assert.equal(byId('word-picture-confirm').hidden, true);
    byId('word-picture-confirm').click();
    assert.equal(requests.length, 1);
});
