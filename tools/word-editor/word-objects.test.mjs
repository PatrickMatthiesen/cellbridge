import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertNotSameNode, assertSameNode } from './test-assets.mjs';
import {
    run, paragraph, typography, conflictResponse, openWord, textNode, select, typeText,
    saveShortcut, press, change, plain, reviewable, collaborative, peerRevision,
    revision, comment, reviewItem, draftText, submitReview, assertReviewSave, pasteSuggestion,
} from './word.fixture.mjs';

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
    assertSameNode(reviewItem(fixture, 'comment', note.id), card);

    card.focus();
    byId('undo').click();
    assert.equal(jump.disabled, true);
    assert.equal(resolve.disabled, true);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(saves.slice(1).map(({ body }) => body.restore), ['proof-2', 'proof-3']);
    assert.equal(editor.querySelector('[data-object-edit="text"]').textContent, 'New cell');
    assertSameNode(reviewItem(fixture, 'comment', note.id), card);
    assertSameNode(document.activeElement, card);

    jump.click();
    assert.equal(card.getAttribute('aria-current'), 'true');
    assert.equal(byId('review-position').textContent, '1 of 1');
    assertSameNode(document.activeElement, editor.lastElementChild);
    resolve.click();
    await setImmediate();
    assert.equal(saves[3].token, 'token-4');
    assert.equal(saves[3].body.version, 'revision-4');
    assert.deepEqual(saves[3].body.review, { kind: 'resolve', id: note.id, source: note.source });
    const resolved = reviewItem(fixture, 'comment', note.id);
    assertNotSameNode(resolved, card);
    assert.equal(resolved.querySelector('.review-jump').textContent, 'Resolved comment');
    assertNoNode(resolved.querySelector('[data-review-action]'));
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
    assertSameNode(fixture.document.activeElement, heading);
    assertNoNode(editor.querySelector('[data-comment-id]'));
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

test('Word stops at the last safe restore proof after trimming saved typing histories', async t => {
    const fixture = await openWord(t, { data: objectDocument, history: true, objectResponse: updateTableText });
    const { editor, byId, saves } = fixture;
    await saveTableText(fixture, 'Before typing');
    let body = 'First';
    for (let index = 1; index <= 9; index++) {
        await typeText(fixture, textNode(fixture, editor, body), body.length, '!');
        body += '!';
        await saveTableText(fixture, 'Cell ' + index);
    }
    for (let index = 9; index >= 1; index--) {
        byId('undo').click();
        await setImmediate();
        assert.equal(editor.firstElementChild.textContent, body);
        if (index === 1) break;
        byId('undo').click();
        body = body.slice(0, -1);
        assert.equal(editor.firstElementChild.textContent, body);
    }
    assert.equal(editor.querySelector('[data-object-edit="text"]').textContent, 'Before typing');
    assert.equal(body, 'First!');
    assert.equal(byId('undo').disabled, true);
    assert.equal(saves.filter(({ body }) => body.restore).length, 9);
    byId('redo').click();
    await setImmediate();
    assert.equal(editor.querySelector('[data-object-edit="text"]').textContent, 'Cell 1');
    byId('redo').click();
    assert.equal(editor.firstElementChild.textContent, 'First!!');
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
    assertSameNode(document.activeElement, editor);
    assert.equal(buttons()[1].textContent, 'Second');
    assertSameNode(buttons()[2], last);
    last.focus();
    press(fixture, document.activeElement, 'y', { ctrlKey: true });
    await setImmediate();
    assertSameNode(document.activeElement, last);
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
    assertSameNode(byId('word-cell-edit').parentElement, target.closest('td'));
    assertSameNode(document.activeElement, byId('word-cell-text'));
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
    assertSameNode(document.activeElement, editor.querySelector('[data-object-edit="text"]'));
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
    assertSameNode(document.activeElement, byId('object-width'));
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
    assertSameNode(document.activeElement, targets()[0]);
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
    assertSameNode(document.activeElement, destination);
    assert.equal(scroll, 'start');
    assert.equal(document.URL, url);
    assert.equal(footnote.getAttribute('contenteditable'), 'false');
    assert.equal(footnote.querySelector('sup').previousSibling.textContent, 'Before');
    assert.equal(footnote.querySelector('sup').nextSibling.textContent, ' after');
    assert.equal(footnote.querySelector('sup').getAttribute('aria-label'), 'Footnote 1');
    assert.equal(footnote.querySelector('[role="note"]').textContent, '1. <img src=x> Note');
    assertNoNode(footnote.querySelector('img'));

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
    assertSameNode(document.activeElement, heading);
    assert.equal(outline.getAttribute('aria-current'), 'location');
    assert.equal(byId('font-size').selectedOptions[0].textContent, '31 pt');
    assert.equal(byId('style-normal').disabled, true);
    assert.equal(byId('style-heading1').getAttribute('aria-pressed'), 'true');
    editor.focus();
    assert.equal(byId('style-normal').disabled, false);
    assert.equal(outline.hasAttribute('aria-current'), false);
    outline.click();
    assertSameNode(document.activeElement, heading);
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
    assertNoNode(editor.querySelector('.word-link, a, [data-paste-link]'));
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
    assertNoNode(editor.querySelector('img, a, script, style, svg, iframe, [onclick], [data-paste-font]'));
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
    assertSameNode(document.activeElement, byId('find-toggle'));
    trigger.click();
    byId('paragraph-settings').click();
    change(fixture, byId('paragraph-left'), '12');
    press(fixture, byId('paragraph-left'), 'Escape');
    assert.equal(panel.open, true);
    assertSameNode(document.activeElement, byId('paragraph-cancel'));
    select(fixture, textNode(fixture, editor, 'Second'), 1);
    assert.equal(panel.open, true);
    byId('paragraph-apply').click();
    assert.match(byId('paragraph-error').textContent, /selection or document changed/);
    assert.equal(byId('paragraph-left').value, '12');
    assert.equal(editor.lastElementChild.style.marginLeft, '');
    byId('paragraph-cancel').click();
    assertSameNode(document.activeElement, editor);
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
        assertSameNode(commands.get(id).node, byId(id));
    }
    for (const button of document.querySelectorAll('[data-command-ref]')) {
        const id = button.dataset.commandRef;
        assertSameNode(commands.get(id).node, byId(id));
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
    assertNoNode(editor.querySelector('script'));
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
    assertNoNode(html.querySelector('button, input, [tabindex], [contenteditable], [data-comment-id], script'));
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
    assertSameNode(document.activeElement, editor);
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
