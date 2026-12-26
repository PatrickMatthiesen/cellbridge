import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode } from './test-assets.mjs';
import {
    run, paragraph, cell, table, uploadedPng, originalPicture, openWord, reviewLocalObjectEdits, menuItem,
    tableAction, tablePointer, insertParagraph, wordCommands,
} from './word-authoring.fixture.mjs';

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
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().anchorNode.textContent, 'First');
    assert.equal(document.getSelection().anchorOffset, 0);
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'z', ctrlKey: true, bubbles: true, cancelable: true }));
    await setImmediate();
    assert.equal(requests[2].restore, 'inserted');
    assert.match(editor.textContent, /^HiFirst/);
    assertNoNode(editor.querySelector('img'));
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
    assertNoNode(editor.querySelector('img'));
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
    assertSameNode(document.activeElement, selected);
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
    assertSameNode(document.activeElement, image);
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
    assertNoNode(editor.querySelector('.word-table'));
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
        assertSameNode(document.activeElement, editor);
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
            assertNoNode(editor.querySelector('.word-picture-handle'));
            assertNoNode(document.querySelector('.word-picture-guide'));
            tablePointer(word, document, 'pointerup', 400, 200);
        } else pointer(reason);
        assertNoNode(document.querySelector('.word-picture-guide'));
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
        assertNoNode(word.editor.querySelector('.word-picture-handle'));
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
    assertSameNode(document.activeElement, byId('word-picture-file'));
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
    assertSameNode(document.activeElement, editor.querySelector('img[data-table-paragraph="2"]'));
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
    assertSameNode(document.activeElement, byId('word-picture-file'));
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
    assertSameNode(document.activeElement, byId('object-cancel'));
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
    assertNoNode(byId('object-dialog').querySelector('[aria-controls="editor-recovery"]'));
    assert.equal(document.body.hasAttribute('data-word-recovery'), false);
    assert.equal(byId('object-apply').disabled, true);
});

test('read-only documents and protected structures expose no structural editing controls', async t => {
    const readOnly = await openWord(t, { canEdit: false, initialPicture: originalPicture });
    assert.equal(readOnly.byId('word-insert-picture').disabled, true);
    assert.equal(readOnly.byId('word-insert-table').disabled, true);
    assertNoNode(readOnly.editor.querySelector('[data-word-cell]'));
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
        assertNoNode(editor.querySelector('[data-object-edit]'));
        assertNoNode(editor.querySelector('[data-word-cell]'));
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
    assertSameNode(document.activeElement, editor);
    assert.equal(panel.open, false);

    picture.click();
    assert.equal(panel.style.left, '265px');
    assert.equal(panel.style.top, '240px');
    escape();
    assert.equal(panel.open, false);
    assertSameNode(document.activeElement, picture);
    picture.click();
    word.input('object-alt', 'Keep this description');
    editor.focus();
    assert.equal(panel.open, true);
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assertSameNode(document.activeElement, editor);
    escape();
    assert.equal(panel.open, true);
    assert.equal(byId('object-alt').value, 'Keep this description');
    assertSameNode(document.activeElement, byId('object-cancel'));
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
    assertSameNode(document.activeElement, byId('word-cell-text'));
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
        assertSameNode(document.activeElement, byId('word-cell-text'));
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
    assertSameNode(document.activeElement, rich);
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
    assertNoNode(rich.querySelector('strong'));
    assert.equal(byId('word-cell-apply').disabled, true);
    assert.ok(press('z', { metaKey: true, shiftKey: true }));
    assert.equal(rich.querySelector('strong').textContent, 'irs');
    assert.ok(press('F10', { altKey: true }));
    assertSameNode(document.activeElement, byId('word-cell-apply'));
    assert.ok(press('F10', { altKey: true }));
    assertSameNode(document.activeElement, rich);
    assert.equal(document.getSelection().toString(), 'irs');
    assert.ok(press('Tab'));
    await setImmediate();
    const defaults = { bold: false, italic: false, strike: false, underline: false, color: null, font: null, size: null };
    assert.deepEqual(requests[0].objectEdit, { source: 1, tableParagraph: 0, runs: [
        { ...defaults, ...first, text: 'F' }, { ...defaults, ...first, text: 'irs', bold: true },
        { ...defaults, ...first, text: 't' }, { ...defaults, ...second },
    ] });
    assertNoNode(byId('word-cell-rich'));
    assertSameNode(document.activeElement, byId('word-cell-text'));
    assert.equal(byId('word-cell-text').hidden, false);
    assert.ok(press('Tab', { shiftKey: true }));
    assertSameNode(document.activeElement, byId('word-cell-rich'));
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
    assertNoNode(rich.querySelector('a'));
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
    assertSameNode(document.activeElement, rich);
    assert.equal(mark('bold').disabled, true);
    assert.equal(byId('undo').disabled, true);
    assert.equal(byId('word-cell-apply').disabled, true);
    assert.equal(rich.getAttribute('aria-readonly'), 'true');
    paste('Blocked');
    press('b', { ctrlKey: true });
    assert.equal(rich.querySelector('s').textContent, 'Unsaved');
    assertNoNode(rich.querySelector('strong'));
    document.querySelector('[aria-controls="editor-recovery"]').click();
    const dialog = byId('editor-recovery');
    const [local, original] = dialog.querySelectorAll('textarea');
    assert.match(local.value, /Table paragraph 1\nUnsaved\n  strike: "Unsaved"/);
    assert.match(original.value, /Table paragraph 1\nSample/);
    dialog.close();
    rich.focus();
    press('Escape');
    assertNoNode(byId('word-cell-rich'));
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
    assertSameNode(document.activeElement, rich);
    assert.equal(document.getSelection().anchorOffset, 3);
    const text = document.getSelection().anchorNode;
    text.insertData(3, 'X');
    document.getSelection().collapse(text, 4);
    rich.dispatchEvent(new window.InputEvent('input', { bubbles: true, data: 'X', inputType: 'insertText' }));
    await setImmediate();
    assert.equal(rich.textContent, 'SamXple');
    assert.equal(byId('word-cell-apply').disabled, false);
    editor.firstElementChild.click();
    assertSameNode(document.activeElement, rich);
    press('Tab');
    await setImmediate();
    assertSameNode(document.activeElement, rich);
    assert.equal(rich.getAttribute('contenteditable'), 'true');
    assert.match(byId('word-cell-error').textContent, /locked/);
    assert.equal(document.getSelection().anchorOffset, 4);
    assert.deepEqual(requests[0].objectEdit.runs, [{ text: 'SamXple', bold: true, italic: false, strike: false,
        underline: false, color: '#334455', size: null, font: null, sourceRun: 0 }]);
    press('s', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual(requests[1], requests[0]);
    assertNoNode(byId('word-cell-rich'));
});

test('rich table flags never grant editing for a read-only document or a hyperlink', async t => {
    for (const options of [{ canEdit: false }, { canWrite: false }, { runs: [{ ...run('Link'), link: 'https://example.test' }] }]) {
        const initialTable = structuredClone(table);
        Object.assign(initialTable.rows[0].cells[0].paragraphs[0], { canEditRuns: true, runs: options.runs ?? [run('Sample')] });
        const { editor, byId, requests } = await openWord(t, { initialTable, ...options });
        editor.querySelector('table td p').click();
        assert.equal(byId('word-cell-edit').hidden, true);
        assertNoNode(byId('word-cell-rich'));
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
    assertSameNode(document.activeElement, input);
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
    assertNoNode(input.closest('.ProseMirror'));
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
    assertSameNode(document.activeElement, input);
    assert.ok(editor.querySelector('.word-footnote[data-word-note="endnote"]').contains(input));
    assert.equal(input.value, 'Appendix');
    word.input(input.id, 'Details');
    assert.equal(byId('word-note-delete').disabled, true);
    noteKey(word, 'Enter');
    await setImmediate();
    assert.deepEqual(requests[0]?.referenceEdit, { kind: 'editEndnote', source: 1, noteId: 7, text: 'Details' });
    assertSameNode(document.activeElement, editor.querySelector('.word-footnote[data-word-note="endnote"]'));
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
        assertNoNode(word.editor.querySelector('[data-word-note]'));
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
    assertSameNode(document.activeElement, input);
    word.input(input.id, 'Moved note');
    noteKey(word, 'Enter');
    await setImmediate();
    assert.equal(requests[0].paragraphs[2].noteAnchors[1].offset, 2);
    assert.deepEqual(requests[1]?.referenceEdit, { kind: 'editEndnote', source: 2, noteId: 7, text: 'Moved note' });
    assert.equal(input.readOnly, true);
    assert.equal(input.value, 'Moved note');
    assert.ok(editor.lastElementChild.contains(input));
    noteKey(word, 'Escape');
    assertNoNode(input.closest('.ProseMirror'));
    assert.match(editor.lastElementChild.textContent, /Appendix/);
});
