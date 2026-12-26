import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, assertSameNodes } from './test-assets.mjs';
import {
    run, paragraph, typography, imported, conflictResponse, openWord, textNode, select, typeText,
    saveShortcut, press, change, hidePage, plain, reviewable, mergeable, remote, collaborative, peerRevision,
    revision, comment, reviewItem, reviewAction, draftText, submitReview, assertReviewSave, pasteSuggestion,
    wordCommands,
} from './word.fixture.mjs';

test('Word keeps an immediate keyboard jump to the beginning after focus', async t => {
    const fixture = await openWord(t);
    const { editor, document } = fixture;
    const first = textNode(fixture, editor, 'Alpha');
    const selection = document.getSelection();
    select(fixture, first, 3);
    editor.blur();
    editor.focus();
    press(fixture, editor, 'Home');
    assertSameNode(selection.focusNode, first);
    assert.equal(selection.focusOffset, 0);
    const last = textNode(fixture, editor, 'Next paragraph');
    select(fixture, last, 3);
    editor.blur();
    editor.focus();
    press(fixture, editor, 'Home', { ctrlKey: true });
    assertSameNode(selection.focusNode, first);
    assert.equal(selection.focusOffset, 0);
    press(fixture, editor, 'End', { ctrlKey: true });
    assertSameNode(selection.focusNode, last);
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
    assertSameNode(document.activeElement, editor);
    const selection = document.getSelection();
    const refreshedSecond = textNode(fixture, editor, 'Second');
    assertSameNode(selection.anchorNode, refreshedSecond);
    assert.equal(selection.anchorOffset, 5);
    assertSameNode(selection.focusNode, refreshedSecond);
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
    assertSameNode(document.activeElement, preview);
    const selection = document.getSelection();
    assert.equal(selection.toString(), 'eserved table');
    assertSameNode(selection.anchorNode, textNode(fixture, preview, 'table cell'));
    assert.equal(selection.anchorOffset, 5);
    assertSameNode(selection.focusNode, textNode(fixture, preview, 'Preserved '));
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
    assertSameNode(document.activeElement, refreshed);
    assert.equal(selection.toString(), 'lected');
    assertSameNode(selection.anchorNode, textNode(fixture, refreshed, 'Selected text'));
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
    assertNoNode(byId('word-object-menu'));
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
                assertSameNode(document.activeElement, editor);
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
    assertNoNode(byId('review-items').querySelector('[data-comment-id]'));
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
    assertSameNode(document.activeElement, next);
    assert.equal(current().dataset.source, '1');
    assert.equal(position.textContent, '2 of 2');
    assert.equal(next.getAttribute('aria-disabled'), 'true');
    next.click();
    assertSameNodes(locations.map(([node]) => node), [...editor.children].map(block => block.querySelector('[data-revision-id]')));
    assert.deepEqual(locations.map(([, block]) => block), Array(editor.children.length).fill('center'));

    editor.firstElementChild.querySelector('[data-revision-id]').click();
    assertSameNode(document.activeElement, current());
    assert.equal(position.textContent, '1 of 2');
    editor.firstElementChild.querySelector('[data-comment-id]').click();
    const note = reviewItem(fixture, 'comment', '3');
    assertSameNode(document.activeElement, note);
    assert.equal(filter.value, 'open');
    assert.equal(next.getAttribute('aria-label'), 'Next thread');
    assert.equal(position.textContent, '1 of 1');
    assertNoNode(byId('review-items').querySelector('[data-revision-id]'));
    reviewAction(fixture, 'comment', '3', 'reply');
    draftText(fixture, 'Draft reply');
    assert.equal(previous.getAttribute('aria-disabled'), 'true');
    assert.equal(next.getAttribute('aria-disabled'), 'true');
    assert.equal(filter.disabled, true);
    next.click();
    change(fixture, filter, 'changes');
    editor.firstElementChild.querySelector('[data-revision-id]').click();
    assert.equal(filter.value, 'open');
    assertSameNode(current(), note);
    assertSameNode(document.activeElement, byId('review-text'));
    assert.equal(byId('review-text').value, 'Draft reply');
    byId('review-cancel').click();
    assertSameNode(document.activeElement, note.querySelector('[data-review-action="reply"]'));
    editor.firstElementChild.querySelector('[data-revision-id]').click();
    assert.equal(filter.value, 'changes');
    assert.equal(next.getAttribute('aria-label'), 'Next change');

    change(fixture, byId('review-mode'), 'viewing');
    byId('review-toggle').click();
    next.click();
    assert.equal(current().dataset.source, '1');
    assert.equal(position.textContent, '2 of 2');
    assertSameNode(locations.at(-1)[0], editor.lastElementChild);
    assert.equal(locations.at(-1)[1], 'center');
    assertNoNode(current().querySelector('[data-review-action]'));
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
    assertSameNode(current(), nestedCard);
    assert.equal(position.textContent, '1 of 2');
    assert.equal(locations.at(-1), first.id);
    next.focus();
    next.click();
    assertSameNode(document.activeElement, next);
    assert.equal(current().dataset.commentId, last.id);
    assert.equal(position.textContent, '2 of 2');
    assert.equal(locations.at(-1), last.id);

    filter.focus();
    change(fixture, filter, 'all');
    assertSameNode(document.activeElement, filter);
    assert.equal(current().dataset.commentId, last.id);
    assert.equal(position.textContent, '3 of 3');
    assert.deepEqual(cards(), [first.id, reply.id, nested.id, resolved.id, last.id]);
    change(fixture, filter, 'open');
    editor.querySelector(`[data-comment-id="${resolved.id}"]`).click();
    assert.equal(filter.value, 'all');
    assert.equal(current().dataset.commentId, resolved.id);
    assertSameNode(document.activeElement, current());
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
    assertSameNode(document.activeElement, current());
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
    assertSameNode(document.activeElement, jump());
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
        assertSameNode(document.activeElement, current);
        assert.equal(locations.at(-1), nextId);
    }

    await decide(paragraphBreak.id, 'accept', joined.id, '2 of 3');
    await decide(shifted.id, 'reject', joined.id, '2 of 2');
    await decide(joined.id, 'reject', earlier.id, '1 of 1');
    reviewAction(fixture, 'revision', earlier.id, 'accept');
    await setImmediate();
    assert.equal(byId('review-filter').value, 'open');
    assert.equal(position.textContent, '1 of 1');
    assertSameNode(document.activeElement, reviewItem(fixture, 'comment', note.id));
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
    assertSameNode(document.activeElement, card);
    assert.equal(byId('review-next').getAttribute('aria-disabled'), 'true');
    await setImmediate();
    assert.equal(byId('review-position').textContent, '1 of 2');
    assert.equal(card.getAttribute('aria-current'), 'true');
    assert.equal(byId('review-next').getAttribute('aria-disabled'), 'false');
    assertSameNode(document.activeElement, action);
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
        assertSameNode(document.activeElement, toggle);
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
    assertSameNode(document.activeElement, next);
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
    assertNoNode(editor.querySelector('#suggest-actions'));
    assert.equal(editor.firstElementChild.textContent, 'First');

    await typeText(fixture, textNode(fixture, editor, 'First'), 5, ' revised');
    press(fixture, editor, 'Enter', { ctrlKey: true });
    await setImmediate();
    assert.equal(saves.length, 1);
    assertReviewSave(fixture, 1, { kind: 'suggest', source: 0, text: 'First revised' });
    assert.equal(editor.firstElementChild.textContent, 'First revised');
    assert.equal(editor.querySelector('.revision-insert').textContent, ' revised');
    assertNoNode(editor.querySelector('#suggest-actions'));
});


test('inline suggestion replacements protect other paragraphs and keep draft undo local', async t => {
    const data = { ...imported, canReview: true, revisions: [], comments: [], layout: { blocks: [{}, {}, { bookmark: 2 }] } };
    const fixture = await openWord(t, { data });
    const { editor, byId, saves } = fixture;
    change(fixture, byId('review-mode'), 'suggesting');
    const first = textNode(fixture, editor, 'Alpha');
    const next = textNode(fixture, editor, 'Next paragraph');
    select(fixture, first, 0, next, 4);
    pasteSuggestion(fixture, 'Crossing a protected block');
    assertNoNode(editor.querySelector('#suggest-actions'));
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
    assertNoNode(editor.querySelector('#suggest-actions'));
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
    assertNoNode(editor.querySelector('#suggest-actions'));
    select(fixture, first, 0, second, 6);
    pasteSuggestion(fixture, 'New\nChanged');
    assert.match(byId('notice-text').textContent, /bookmarked text/);
    assertNoNode(editor.querySelector('#suggest-actions'));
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
    assertNoNode(editor.querySelector('.suggest-delete'));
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
    assertNoNode(editor.querySelector('#suggest-actions'));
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
    assertNoNode(editor.querySelector('[data-revision-id]'));
    assertNoNode(reviewItem(fixture, 'revision', inserted.id).querySelector('[data-review-action]'));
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
    assertNoNode(editor.querySelector(`[data-revision-id="${inserted.id}"]`));
    assert.equal(editor.querySelector(`[data-revision-id="${deleted.id}"]`)?.textContent, 'old');
    assert.equal(reviewItem(fixture, 'revision', deleted.id).getAttribute('aria-current'), 'true');
    assert.equal(byId('review-position').textContent, '1 of 1');

    reviewAction(fixture, 'revision', deleted.id, 'reject');
    await setImmediate();
    assertReviewSave(fixture, 3, { kind: 'reject', id: deleted.id, source: 0 });
    assertNoNode(editor.querySelector('[data-revision-id]'));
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
    assertSameNode(document.activeElement, reviewItem(fixture, 'comment', '41'));
    reviewAction(fixture, 'comment', '41', 'reopen');
    await setImmediate();
    assertReviewSave(fixture, 4, { kind: 'reopen', id: '41', source: 1 });
    reviewAction(fixture, 'comment', '41', 'deleteComment');
    await setImmediate();
    assertReviewSave(fixture, 5, { kind: 'deleteComment', id: '41', source: 1 });
    assertNoNode(byId('review-panel').querySelector('[data-comment-id]'));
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
    assertSameNode(document.activeElement, thread);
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
        assertSameNode(document.activeElement, input);
        assert.equal(close.disabled, false);
        close.click();
        assert.equal(panel.hidden, true);
        assert.equal(form.hidden, true);
        assertSameNode(document.activeElement, toggle);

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
        assertSameNode(document.activeElement, input);
        press(fixture, input, 'Escape');
        assert.equal(panel.hidden, true);
        add.click();
        assert.equal(input.value, 'Retain this text');
        byId('review-cancel').click();
        assert.equal(byId('save-status').textContent, 'Saved');
        assert.equal(form.hidden, true);
        assert.equal(input.value, '');
        assertSameNode(document.activeElement, add);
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
    assertNoNode(editor.querySelector('[data-revision-id]'));
});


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
    assertSameNode(document.activeElement, editor);
    assertSameNode(document.getSelection().anchorNode.parentElement.closest('h2'), editor.querySelector('h2'));
    assert.equal(document.getSelection().anchorOffset, 0);
    assert.equal(scrolled, 'start');
    editor.querySelector('h3').scrollIntoView = () => {};
    headings[1].run();
    assertSameNode(document.activeElement, editor.querySelector('h3'));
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
    assertSameNode(document.activeElement, editor);
    assertSameNode(document.getSelection().anchorNode.parentElement.closest('h1'), editor.querySelector('h1'));
    assertSameNode(scrolled, editor.querySelector('h1'));
    items.find(item => item.navigate && item.label === 'Footnote 1').run();
    assertSameNode(scrolled, editor.querySelector('.word-footnote'));
    assertSameNode(document.activeElement, editor.lastElementChild);
    items.find(item => item.navigate && item.label.includes('Check this')).run();
    assert.equal(byId('review-panel').hidden, false);
    assertSameNode(document.activeElement, reviewItem(fixture, 'comment', '17'));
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
    assertSameNode(document.activeElement, byId('link-url'));
    assert.equal(byId('link-text').value, 'Alpha Omega');
    assert.equal(byId('link-open').hasAttribute('href'), false);
    byId('link-url').value = link;
    byId('link-apply').click();
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'Alpha Omega');
    assert.equal(editor.querySelector('.word-link').textContent, 'Alpha Omega');
    assertNoNode(editor.querySelector('a'));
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
    assertNoNode(editor.querySelector('.word-link'));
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
    assertNoNode(editor.querySelector('img, a'));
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
    assertNoNode(editor.querySelector('.word-link'));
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
    assertNoNode(editor.querySelector('sub'));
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
    assertNoNode(reloaded.editor.querySelector('sup'));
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
    assertSameNode(document.activeElement, editor);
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
    assertSameNode(selection.anchorNode, selection.getRangeAt(0).endContainer);
    assertSameNode(selection.focusNode, selection.getRangeAt(0).startContainer);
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
        assertSameNode(document.activeElement, editor);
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
    assertSameNode(document.activeElement, font);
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
