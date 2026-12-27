import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode } from './test-assets.mjs';
import {
    assets, run, paragraph, cell, table, originalPicture, openWord, reviewLocalObjectEdits, tablePointer,
    insertParagraph, wordCommands,
} from './word-authoring.fixture.mjs';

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
    assertNoNode(row.node.closest('[hidden]'));
    row.node.click();
    assert.equal(byId('object-dialog').open, false);
    await setImmediate();
    assert.deepEqual(requests[0].tableEdit, { kind: 'insertRow', row: 2, column: 2, source: 1 });
    const picture = editor.querySelector('img[data-object-edit="picture"]');
    picture.click();
    assert.equal(byId('object-dialog').open, true);
    byId('object-cancel').click();
    assertSameNode(document.activeElement, picture);
    assert.equal(pictureTab.hidden, false);
    assert.equal(tableTab.hidden, true);
    assert.equal(row.isDisabled(), true);
    pictureTab.click();
    assert.ok(picture.hasAttribute('data-picture-selected'));
    assert.equal(byId('word-picture-name').disabled, true);
    assert.equal(byId('word-remove-picture').disabled, true);
    byId('word-picture-alt-command').click();
    assertSameNode(document.activeElement, byId('object-alt'));
    byId('object-cancel').click();
    byId('word-replace-picture').click();
    assertSameNode(document.activeElement, byId('word-picture-file'));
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
    assertSameNode(word.document.activeElement, word.byId('word-page-header'));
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
    assertSameNode(document.activeElement, editor);
    assert.ok(heading.contains(document.getSelection().anchorNode));
    assert.equal(byId('object-dialog').open, false);
    const button = link.parentElement.querySelector('.word-edit-reference');
    button.focus();
    assert.ok(wordCommands(word).suggested.includes('word-edit-entry'));
    button.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    assert.ok(byId('object-dialog').matches('[open][data-editor-panel]'));
    assertSameNode(document.activeElement, byId('word-reference-text'));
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
    assertNoNode(heading.querySelector('button'));
    assert.equal(byId('object-dialog').open, false);
    const text = document.createTreeWalker(heading, 4).nextNode();
    text.data = 'Schedule update';
    document.getSelection().collapse(text, text.length);
    await setImmediate();
    word.click('save');
    await setImmediate();
    assert.equal(requests[0].paragraphs[4].runs.map(r => r.text).join(''), 'Schedule update');
    assert.equal(requests[0].referenceEdit, undefined);
    assertSameNode(byId('word-bookmark-4'), heading);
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
    assertNoNode(caption.querySelector('button'));
    caption.focus();
    wordCommands(word).items.find(item => item.id === 'word-edit-caption').run();
    const prefix = byId('word-caption-prefix');
    const text = byId('word-caption-text');
    assert.equal(byId('object-dialog').open, false);
    assert.ok(caption.contains(prefix) && caption.contains(text));
    assertSameNode(document.activeElement, text);
    assert.equal(prefix.value, 'Figure ');
    assert.equal(byId('word-caption-number').textContent, '1');
    assert.equal(byId('word-caption-number').getAttribute('contenteditable'), 'false');
    assert.equal(text.value, '. Routes');
    captionKey(word, 'Tab', { shiftKey: true });
    assertSameNode(document.activeElement, prefix);
    word.input(prefix.id, 'Map ');
    captionKey(word, 'Tab');
    assertSameNode(document.activeElement, text);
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
    assertSameNode(document.activeElement, prefix);
    assert.equal(prefix.selectionStart, 2);
    word.input(prefix.id, 'Map ');
    assert.equal(window.dispatchEvent(new window.Event('beforeunload', { cancelable: true })), false);
    captionKey(word, 'Escape');
    assert.equal(caption.innerHTML, preview);
    assert.equal(window.dispatchEvent(new window.Event('beforeunload', { cancelable: true })), true);
    caption.dispatchEvent(new window.MouseEvent('dblclick', { bubbles: true }));
    assertSameNode(document.activeElement, byId('word-caption-text'));
    word.input('word-caption-text', '');
    prefix.focus();
    assert.equal(prefix.readOnly, false);
    word.input(prefix.id, '');
    assert.equal(byId('word-caption-number').textContent, '12');
    byId('find-toggle').focus();
    await setImmediate();
    assertSameNode(document.activeElement, byId('find-toggle'));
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
    assertSameNode(document.activeElement, prefix);
    assert.equal(prefix.getAttribute('aria-invalid'), 'true');
    assert.match(error.textContent, /before figure number/);
    word.input(text.id, 'x'.repeat(2049));
    assert.match(error.textContent, /before figure number/);
    word.input(prefix.id, 'Map ');
    assert.equal(prefix.hasAttribute('aria-invalid'), false);
    assert.equal(error.textContent, '');
    captionKey(word, 'Enter');
    assertSameNode(document.activeElement, text);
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
    assertSameNode(word.document.activeElement, input);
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
        assertNoNode(word.editor.querySelector('.word-edit-reference'));
        assertNoNode(word.editor.querySelector('[data-word-reference="caption"]'));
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
    assertSameNode(document.activeElement, editor);
    assert.equal(dialog.open, true);
    assert.equal(byId('word-insert-table').disabled, true);
    await word.submit();
    assert.deepEqual(requests, [{ version: 'v1', token: 'token-1',
        pageSetup: { ...page, width: page.height, height: page.width } }]);
    assert.equal(document.documentElement.style.getPropertyValue('--page-width'), '612.15pt');
    assert.equal(dialog.open, false);
    assertSameNode(document.activeElement, editor);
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
    assertSameNode(word.document.activeElement, gap);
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
    assertSameNode(document.activeElement, byId('word-page-footer-numbering'));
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
    assertSameNode(document.activeElement, byId('word-page-header-distance'));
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
        assertSameNode(document.activeElement, heading);
        for (const [index, node] of body.entries()) assertSameNode(editor.children[index], node);
        assert.equal(document.querySelector('.word-header').textContent, text);
    }
    assert.deepEqual(requests.map(request => request.restore), [undefined, undefined, 'v2', 'v1', 'v4', 'v3']);
});

test('Header history compares pictures in place and refreshes the body when the media changes', async t => {
    const header = text => ({ header: [{ text, align: 'left' }], headerText: text });
    const page = { ...storyDimensions, headerDistance: 24, ...header('Original') };
    const replacement = 'data:image/png;base64,Ag==';
    const word = await openWord(t, {
        initialPicture: originalPicture, page,
        respond({ pageSetup, restore }, revision) {
            const layout = structuredClone(revision.layout);
            Object.assign(layout.page, header(pageSetup?.headerText ?? 'Original'));
            if (restore === 'v2') layout.blocks[2].picture.dataUrl = replacement;
            return { history: revision.version, layout };
        },
    });
    const input = editPageStory(word, 'header');
    word.input(input.id, 'Updated');
    storyKey(word, 'Enter');
    await setImmediate();
    const image = word.editor.querySelector('img');
    assert.equal(image.src, originalPicture.dataUrl);
    const stringify = word.window.JSON.stringify;
    let serializedBlocks = 0;
    word.window.JSON.stringify = (value, ...args) => {
        if (value?.[2]?.picture) serializedBlocks++;
        return stringify(value, ...args);
    };
    word.click('undo');
    await setImmediate();
    assertSameNode(word.editor.querySelector('img'), image);
    word.click('redo');
    await setImmediate();
    assert.equal(word.editor.querySelector('img').src, replacement);
    assert.equal(serializedBlocks, 0);
});

test('A shared numbered footer edits only its label in place and preserves the page fields', async t => {
    const footer = [{ text: 'Project delivery\tPage \f of \v', align: 'left', paragraph: { bold: true } }];
    const word = await openWord(t, { page: { ...storyDimensions, headerDistance: 23.05, footerDistance: 24.45,
        differentFirstPage: true, header: [{ text: 'Depot', align: 'left' }], headerText: 'Depot', firstHeader: [],
        footer, firstFooter: footer, firstFooterShared: true, footerText: 'Project delivery', footerPageNumbering: 'pageOfTotal' } });
    const { document, byId } = word;
    assert.equal(editPageStory(word, 'header'), null);
    const input = editPageStory(word, 'footer');
    assertSameNode(document.activeElement, input);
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
    assertSameNode(replacement.querySelector('.word-header input'), input);
    assertSameNode(document.activeElement, input);
    input.blur();
    await setImmediate();
    assert.equal(byId('object-dialog').open, false);
    assert.match(byId('notice-text').textContent, /locked/);
    assert.equal(input.value, 'Retry this');
    assertSameNode(document.activeElement, input);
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
    assertNoNode(document.querySelector('.word-resize-guide'));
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
