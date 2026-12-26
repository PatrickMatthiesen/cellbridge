import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, assertSameNodes } from './test-assets.mjs';
import {
    shape, revision, conflict, get, change, post, postEdit, proof, chained, restore, groupedRevision,
    firstSlide, secondSlide, thirdSlide, identifiedRevision, placeholderShape, withAppendedSlide,
    openEditor, objectClick, isMenuItemDisabled, slideMenuItems, presenceRevision, groupedChange,
} from './slides-merge.fixture.mjs';

test('Slides Find refreshes its count when a peer changes the deck', async t => {
    const remote = presenceRevision('v2', ['Route map', 'Detail', 'Footer', 'Route notes']);
    const editor = await openEditor(t, [presenceRevision('v1'), remote], { collaboration: true });
    const { document, byId, key } = editor;
    byId('find').click();
    editor.input('find-text', 'route');
    assert.equal(byId('find-result').textContent, 'No matches');

    await editor.advance(5000, 'v2');
    assert.equal(byId('find-result').textContent, '2 matches');
    assertSameNode(document.activeElement, byId('find-text'));
    assert.equal(key(byId('find-text'), 'Enter'), false);
    assert.equal(byId('find-result').textContent, 'Match 1 of 2, slide 1');
    assert.equal(document.querySelector('[data-find-match] textarea').value, 'Route map');
    assert.deepEqual(editor.requests, [get, get]);
});

test('Slides refreshes a clean view and preserves the current slide, focus, selection and scroll', async t => {
    const remote = presenceRevision('v2', ['Title', 'Remote detail', 'Footer', 'Peer second slide']);
    remote.deck.slides[1].shapes.unshift({
        ...remote.deck.slides[1].shapes[0], id: 2, paragraphs: [{ text: 'Peer note', readOnly: true }],
    });
    const editor = await openEditor(t, [presenceRevision('v1'), remote], { collaboration: true });
    editor.byId('next').click();
    editor.edit(0, 'Temporary draft');
    editor.edit(0, 'Another slide');
    editor.edit(0, 'Another draft');
    editor.byId('undo').click();
    assert.equal(editor.byId('undo').disabled, false);
    assert.equal(editor.byId('redo').disabled, false);
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(1, 5, 'backward');
    const rail = editor.byId('thumbnails');
    const stage = editor.byId('canvas').parentElement;
    rail.scrollTop = 34;
    stage.scrollLeft = 18;
    stage.scrollTop = 27;

    await editor.advance(5000, 'v2');

    assert.deepEqual(editor.requests, [get, get]);
    assert.equal(editor.refreshSignals.length, 1);
    assert.equal(editor.refreshSignals[0].aborted, false);
    assert.equal(editor.byId('position').value, 'Slide 2 of 2');
    assert.equal(rail.children[1].getAttribute('aria-current'), 'true');
    assert.equal(editor.thumbnail(0), 'TitleRemote detailFooter');
    assert.deepEqual(editor.values(), ['Peer second slide']);
    const [replacement] = editor.fields();
    assertSameNode(editor.document.activeElement, replacement);
    assert.deepEqual([replacement.selectionStart, replacement.selectionEnd, replacement.selectionDirection], [1, 5, 'backward']);
    assert.deepEqual([rail.scrollTop, stage.scrollLeft, stage.scrollTop], [34, 18, 27]);
    assert.equal(editor.byId('undo').disabled, true);
    assert.equal(editor.byId('redo').disabled, true);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides keeps the focused field when a preceding slide is deleted', async t => {
    const remote = identifiedRevision('v2', [[257, 'Peer second slide'], thirdSlide]);
    const editor = await openEditor(t, [identifiedRevision('v1'), remote], { collaboration: true });
    editor.byId('next').click();
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(1, 5, 'backward');

    await editor.advance(5000, 'v2');

    assert.equal(editor.byId('position').value, 'Slide 1 of 2');
    const [replacement] = editor.fields();
    assert.equal(replacement.value, 'Peer second slide');
    assertSameNode(editor.document.activeElement, replacement);
    assert.deepEqual([replacement.selectionStart, replacement.selectionEnd, replacement.selectionDirection], [1, 5, 'backward']);
});

for (const [label, fieldIndex, remoteShapes] of [
    ['title', 0, [
        { ...placeholderShape(-1, 4, 'Unrelated text box'), role: null },
        { ...placeholderShape(-1, 2, 'Peer title'), x: 12 },
        placeholderShape(-2),
    ]],
    ['body', 1, [
        placeholderShape(-1, 2, 'Peer title'),
        { ...placeholderShape(-2, 4, 'Unrelated text box'), role: null },
        placeholderShape(-2, 3, 'Peer body'),
    ]],
]) {
    test(`Slides keeps focus and caret when a peer first fills the ${label}`, async t => {
        const original = identifiedRevision('v1', [firstSlide, secondSlide]);
        const remote = identifiedRevision('v2', [secondSlide, firstSlide]);
        original.deck.slides[0].shapes = [placeholderShape(-1), placeholderShape(-2)];
        remote.deck.slides[1].shapes = remoteShapes;
        const editor = await openEditor(t, [original, remote], { collaboration: true });
        const field = editor.fields()[fieldIndex];
        field.focus();
        field.setSelectionRange(0, 0);

        await editor.advance(5000, 'v2');

        assert.equal(editor.byId('position').value, 'Slide 2 of 2');
        const replacement = editor.fields().find(field => field.value === `Peer ${label}`);
        assert.ok(replacement);
        assertSameNode(editor.document.activeElement, replacement);
        assert.deepEqual([replacement.selectionStart, replacement.selectionEnd], [0, 0]);
    });
}

for (const [label, slideId, shapes] of [
    ['an unrelated text box has the same bounds', firstSlide[0], [
        { ...placeholderShape(-1, 2, 'Unrelated text box'), role: null },
    ]],
    ['the role is ambiguous', firstSlide[0], [
        placeholderShape(-1, 2, 'Peer title'),
        { ...placeholderShape(-1, 3, 'Another title'), x: 12 },
    ]],
    ['a matching role appears on a replacement slide', secondSlide[0], [placeholderShape(-1, 2, 'Peer title')]],
    ['the refreshed slide has no stable ID', undefined, [placeholderShape(-1, 2, 'Peer title')]],
]) {
    test(`Slides focuses the canvas when ${label}`, async t => {
        const original = identifiedRevision('v1', [firstSlide]);
        const remote = identifiedRevision('v2', [[slideId, '']]);
        original.deck.slides[0].shapes = [placeholderShape(-1), placeholderShape(-2)];
        remote.deck.slides[0].shapes = shapes;
        const editor = await openEditor(t, [original, remote], { collaboration: true });
        editor.fields()[0].focus();

        await editor.advance(5000, 'v2');

        assertSameNode(editor.document.activeElement, editor.byId('canvas'));
    });
}

test('Slides tracks the active slide and focused thumbnail independently when a slide moves', async t => {
    const remote = identifiedRevision('v2', [secondSlide, thirdSlide, firstSlide]);
    const editor = await openEditor(t, [identifiedRevision('v1'), remote], {
        collaboration: true, observeThumbnails: true,
    });
    editor.byId('next').click();
    const rail = editor.byId('thumbnails');
    const [oldFirst] = rail.children;
    oldFirst.focus();

    await editor.advance(5000, 'v2');

    assert.equal(editor.byId('position').value, 'Slide 1 of 3');
    assert.equal(rail.children[0].getAttribute('aria-current'), 'true');
    assertSameNode(editor.document.activeElement, rail.children[2]);
    assert.equal(editor.thumbnail(0), 'Second slide');
    assert.equal(editor.thumbnail(2), '');
    assertSameNodes(editor.thumbnailObserver.targets, rail.children);
    editor.thumbnailObserver.show(oldFirst, true);
    assert.equal(oldFirst.querySelectorAll('.shape').length, 0);
    editor.thumbnailObserver.show(rail.children[2], true);
    assert.equal(editor.thumbnail(2), 'First slide');
});

test('Slides keeps navigation and paragraph editing available with read-only slide management', async t => {
    const data = identifiedRevision('v1');
    data.deck.slideManagementReadOnly = true;
    const saved = identifiedRevision('v2', [[256, 'Updated title'], secondSlide, thirdSlide]);
    saved.deck.slideManagementReadOnly = true;
    const editor = await openEditor(t, [data, saved], { collaboration: true });
    const rail = editor.byId('thumbnails');
    assert.equal(editor.byId('new-slide').disabled, true);
    editor.byId('slide-actions').click();
    const actions = slideMenuItems(editor.document);
    for (const label of ['Add slide at end', 'Move slide earlier', 'Move slide later', 'Delete slide'])
        assert.ok(isMenuItemDisabled(actions.get(label)), label);
    assert.equal(isMenuItemDisabled(actions.get('Slide background…')), false);
    editor.key(editor.document.activeElement, 'Escape');
    assert.equal(rail.children.length, 3);
    assertNoNode(rail.querySelector('.thumbnail-section'));
    editor.byId('next').click();
    assert.deepEqual(editor.values(), ['Second slide']);
    rail.firstElementChild.click();
    editor.edit(0, 'Updated title');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Updated title'))]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

for (const [label, original, remote, selectedText] of [
    ['at the same position', [firstSlide, secondSlide, thirdSlide], [firstSlide, thirdSlide], 'Third slide'],
    ['at the clamped position', [firstSlide, secondSlide], [firstSlide], 'First slide'],
]) {
    test(`Slides focuses the canvas ${label} when the active slide is deleted`, async t => {
        const editor = await openEditor(t, [identifiedRevision('v1', original), identifiedRevision('v2', remote)],
            { collaboration: true });
        editor.byId('next').click();
        editor.fields()[0].focus();

        await editor.advance(5000, 'v2');

        assert.equal(editor.byId('position').value, `Slide ${remote.length} of ${remote.length}`);
        assert.deepEqual(editor.values(), [selectedText]);
        assertSameNode(editor.document.activeElement, editor.byId('canvas'));
    });
}

test('Slides keeps focus when a peer moves an appended slide and fills its body', async t => {
    const appended = [259, 'Added slide title'];
    const saved = identifiedRevision('v3', [firstSlide, secondSlide, appended]);
    const remote = identifiedRevision('v4', [appended, firstSlide, secondSlide]);
    const title = placeholderShape(-1, 2, appended[1]);
    saved.deck.slides[2].shapes = [title, placeholderShape(-2)];
    remote.deck.slides[0].shapes = [title, placeholderShape(-2, 3, 'Peer body')];
    const editor = await openEditor(t, [identifiedRevision('v1', [firstSlide, secondSlide]),
        withAppendedSlide(identifiedRevision('v2', [firstSlide, secondSlide])), proof(saved), remote], { collaboration: true });
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
    editor.edit(0, appended[1]);
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(2, 6);
    editor.save();
    await setImmediate();

    assert.equal(editor.byId('save-status').textContent, 'Saved');
    assertSameNode(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 6]);
    editor.fields()[1].focus();

    await editor.advance(5000, 'v4');

    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 1),
        chained(post('v2', { slide: 2, shape: -1, paragraph: 0, text: appended[1] })), get]);
    assert.equal(editor.byId('position').value, 'Slide 1 of 3');
    const [, replacement] = editor.fields();
    assert.equal(replacement.value, 'Peer body');
    assertSameNode(editor.document.activeElement, replacement);
    assert.deepEqual([replacement.selectionStart, replacement.selectionEnd], [0, 0]);
});

test('Slides keeps a dirty draft when presence reports a peer update', async t => {
    const editor = await openEditor(t, [presenceRevision('v1')], { collaboration: true });
    await editor.advance(4500);
    const previousPolls = editor.presenceRequests.length;
    editor.edit(0, 'Local draft');

    await editor.advance(500, 'v2');

    assert.deepEqual(editor.presenceRequests.slice(previousPolls), ['POST']);
    assert.deepEqual(editor.requests, [get]);
    assert.deepEqual(editor.values(), ['Local draft', 'Detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
});

test('Slides leaves a textarea alone while its input has yet to reach the deck', async t => {
    const editor = await openEditor(t, [presenceRevision('v1')], { collaboration: true });
    const [field] = editor.fields();
    field.focus();
    field.value = 'Pending input';

    await editor.advance(5000, 'v2');

    assert.deepEqual(editor.requests, [get]);
    assertSameNode(editor.document.activeElement, field);
    assert.equal(field.value, 'Pending input');
});

test('Slides passes the document write grant through to collaboration after GET and save', async t => {
    const original = presenceRevision('v1');
    const saved = { ...presenceRevision('v2', ['Local title', 'Detail', 'Footer', 'Another slide']), canWrite: true };
    saved.deck.readOnly = true;
    const editor = await openEditor(t, [original, saved], { collaboration: true });
    assert.equal(editor.snapshot().canWrite, undefined);
    assert.equal(editor.snapshot().canEdit, true);

    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title'))]);
    assert.equal(editor.snapshot().canWrite, true);
    assert.equal(editor.snapshot().canEdit, false);
});

test('Slides keeps local edits made during a peer refresh', async t => {
    const fresh = Promise.withResolvers();
    const editor = await openEditor(t, [presenceRevision('v1'), () => fresh.promise], { collaboration: true });
    await editor.advance(5000, 'v2');
    assert.deepEqual(editor.requests, [get, get]);

    editor.edit(0, 'Local draft');
    fresh.resolve(Response.json(presenceRevision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide'])));
    await setImmediate();

    assert.deepEqual(editor.requests, [get, get]);
    assert.deepEqual(editor.values(), ['Local draft', 'Detail', 'Footer']);
    assert.equal(editor.byId('undo').disabled, false);
    assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
});

for (const delay of ['409 response', 'reconciliation GET']) {
    test(`Slides holds an offline draft after a delayed autosave ${delay}`, async t => {
        const pending = Promise.withResolvers();
        const remote = presenceRevision('v2', ['Title', 'Detail', 'Peer footer', 'Another slide']);
        const merged = ['Local title', 'Offline detail', 'Peer footer', 'Another slide'];
        const delayedRead = delay === 'reconciliation GET';
        const autosaveReplies = delayedRead ? [conflict, () => pending.promise] : [() => pending.promise];
        const editor = await openEditor(t, [
            presenceRevision('v1'), ...autosaveReplies, conflict, remote, presenceRevision('v3', merged),
        ], { collaboration: true });
        const autosaveRequests = [get, post('v1', change(0, 'Local title'))];
        if (delayedRead) autosaveRequests.push(get);
        const save = editor.byId('save');
        const syncStatus = editor.document.querySelector('.editor-sync-status');

        editor.edit(0, 'Local title');
        await editor.advance(1500);
        assert.deepEqual(editor.requests, autosaveRequests);
        assert.equal(editor.byId('save-status').dataset.state, 'saving');

        editor.connection(false);
        editor.edit(1, 'Offline detail');
        editor.connection(true, remote.version);
        await setImmediate();
        assert.match(syncStatus.textContent, /Use Save to reconcile your edits/);
        assert.deepEqual(editor.requests, autosaveRequests);

        pending.resolve(delayedRead ? Response.json(remote) : conflict());
        await setImmediate();
        await editor.advance(1500);

        assert.deepEqual(editor.requests, autosaveRequests);
        assert.deepEqual(editor.values(), ['Local title', 'Offline detail', 'Footer']);
        assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
        assert.match(syncStatus.textContent, /Use Save to reconcile your edits/);
        assert.equal(save.disabled, false);

        save.click();
        await setImmediate();

        assert.deepEqual(editor.requests, [
            ...autosaveRequests, post('v1', change(0, 'Local title'), change(1, 'Offline detail')), get,
            post('v2', change(0, 'Local title'), change(1, 'Offline detail')),
        ]);
        assert.deepEqual(editor.values(), merged.slice(0, 3));
        assert.equal(editor.byId('save-status').textContent, 'Saved');
        assert.doesNotMatch(syncStatus.textContent, /Use Save to reconcile your edits/);
    });
}

test('Slides merges disjoint paragraphs and removes stale undo and redo entries', async t => {
    const remote = ['Title', 'Remote detail', 'Remote footer', 'Remote second slide'];
    const saved = ['Local title', ...remote.slice(1)];
    const editor = await openEditor(t, [revision('v1'), conflict, revision('v2', remote), revision('v3', saved)]);
    editor.edit(0, 'Local title');
    editor.edit(1, 'Temporary detail');
    editor.edit(1, 'Detail');
    editor.edit(2, 'Temporary footer');
    editor.byId('undo').click();
    assert.equal(editor.byId('redo').disabled, false);

    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get, post('v2', change(0, 'Local title'))]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    assert.deepEqual(editor.values(), saved.slice(0, 3));
    assert.equal(editor.thumbnail(1), 'Remote second slide');
    assert.equal(editor.byId('redo').disabled, true);
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), remote.slice(0, 3));
});

test('Slides merges grouped text and formatting by shape ID and preserves undo and redo', async t => {
    const remote = groupedRevision('v2', ['Title', 'Peer detail', 'Footer', 'Another slide']);
    const saved = groupedRevision('v3', ['Group heading', 'Peer detail', 'Footer', 'Another slide']);
    saved.deck.slides[0].shapes[0].paragraphs[0].format = { italic: true };
    const editor = await openEditor(t, [groupedRevision('v1'), conflict, remote, saved]);
    const [field] = editor.fields();
    const box = field.closest('.shape');
    assert.ok(box.matches('.grouped.editable'));
    assert.equal(box.style.transform, 'matrix(0, 2, -1, 0, 0, 0)');
    editor.edit(0, 'Group heading');
    field.focus();
    assert.equal(editor.key(field, 'i', { ctrlKey: true }), false);
    editor.save();
    await setImmediate();

    const draft = groupedChange(0, 'Group heading', { italic: true });
    assert.deepEqual(editor.requests, [get, post('v1', draft), get, post('v2', draft)]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    assertSameNode(editor.document.activeElement, field);
    assert.equal(box.style.transform, 'matrix(0, 2, -1, 0, 0, 0)');
    assert.deepEqual(editor.values(), ['Group heading', 'Peer detail', 'Footer', 'Outside the group']);

    const undo = editor.byId('undo');
    const redo = editor.byId('redo');
    undo.click();
    assert.equal(field.parentElement.style.fontStyle, 'normal');
    undo.click();
    assert.equal(field.value, 'Title');
    redo.click();
    redo.click();
    assert.equal(field.parentElement.style.fontStyle, 'italic');
    assert.equal(field.value, 'Group heading');
    assert.equal(editor.fields()[1].value, 'Peer detail');
});

for (const [label, modify] of [
    ['a reparented shape with identical geometry', shapes => { shapes[0].groupPath = [9, 11]; }],
    ['a reparented ancestor with identical geometry', shapes => { shapes[0].groupPath = [8, 10]; }],
    ['missing group ancestry', shapes => { delete shapes[0].groupPath; }],
    ['a duplicate shape ID', shapes => { shapes[1].id = shapes[0].id; }],
    ['a newly locked paragraph', shapes => { shapes[0].paragraphs[0].readOnly = true; }],
]) {
    test(`Slides refuses a grouped edit retry for ${label}`, async t => {
        const fresh = groupedRevision('v2');
        modify(fresh.deck.slides[0].shapes);
        const editor = await openEditor(t, [groupedRevision('v1'), conflict, fresh]);
        editor.edit(0, 'Local group heading');
        editor.save();
        await setImmediate();

        assert.deepEqual(editor.requests, [get, post('v1', groupedChange(0, 'Local group heading')), get]);
        assert.equal(editor.values()[0], 'Local group heading');
        assert.equal(editor.byId('save-status').textContent, 'Reload required');
    });
}

test('Slides preserves edits made during the retry for the next save', async t => {
    const retry = Promise.withResolvers();
    const editor = await openEditor(t, [
        revision('v1'), conflict, revision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide']),
        () => retry.promise, revision('v4', ['Later title', 'Later detail', 'Footer', 'Another slide']),
    ]);
    editor.edit(0, 'Local title');
    editor.edit(1, 'Discarded local detail');
    editor.byId('undo').click();
    assert.equal(editor.byId('redo').disabled, false);
    editor.hide();
    await setImmediate();
    assert.deepEqual(editor.values(), ['Local title', 'Remote detail', 'Footer']);
    assert.equal(editor.byId('redo').disabled, true);

    editor.edit(0, 'Later title');
    editor.edit(1, 'Later detail');
    retry.resolve(Response.json(revision('v3', ['Local title', 'Remote detail', 'Footer', 'Another slide'])));
    await setImmediate();
    assert.deepEqual(editor.values(), ['Later title', 'Later detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [
        get, post('v1', change(0, 'Local title')), get, post('v2', change(0, 'Local title')),
        post('v3', change(0, 'Later title'), change(1, 'Later detail')),
    ]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides refuses an overlapping paragraph edit', async t => {
    const fresh = revision('v2', ['Remote title', 'Detail', 'Footer', 'Another slide']);
    const editor = await openEditor(t, [revision('v1'), conflict, fresh]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get]);
    assert.deepEqual(editor.values(), ['Local title', 'Detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.match(editor.byId('message').textContent, /Copy your edits before reloading/);
});

test('Slides refuses an overlapping edit made during the fresh read', async t => {
    const fresh = Promise.withResolvers();
    const editor = await openEditor(t, [revision('v1'), conflict, () => fresh.promise]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();
    editor.edit(1, 'Later local detail');
    fresh.resolve(Response.json(revision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide'])));
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get]);
    assert.deepEqual(editor.values(), ['Local title', 'Later local detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

for (const [label, original, remote] of [
    ['a moved and edited duplicate paragraph', ['Same', 'Same', 'Footer'], ['Same', 'Remote edit', 'Footer']],
    ['identical text at multiple target positions', ['Same', 'Same', 'Footer'], ['Same', 'Same', 'Footer']],
    ['a new copy of the target text', ['Title', 'Detail', 'Footer'], ['Title', 'Title', 'Footer']],
    ['reordered paragraphs in the edited shape', ['Title', 'Detail', 'Footer'], ['Title', 'Footer', 'Detail']],
]) {
    test(`Slides refuses a retry for ${label}`, async t => {
        const editor = await openEditor(t, [
            revision('v1', [...original, 'Another slide']), conflict, revision('v2', [...remote, 'Another slide']),
        ]);
        editor.edit(0, 'Local edit');
        editor.save();
        await setImmediate();

        assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local edit')), get]);
        assert.deepEqual(editor.values(), ['Local edit', ...original.slice(1)]);
        assert.equal(editor.byId('save-status').textContent, 'Reload required');
        assert.match(editor.byId('message').textContent, /Copy your edits before reloading/);
    });
}

test('Slides refuses an ambiguous edit made during the fresh read', async t => {
    const fresh = Promise.withResolvers();
    const editor = await openEditor(t, [
        revision('v1', ['Same', 'Same', 'Footer', 'Another slide']), conflict, () => fresh.promise,
    ]);
    editor.edit(2, 'Local footer');
    editor.save();
    await setImmediate();
    editor.edit(0, 'Later local edit');
    fresh.resolve(Response.json(revision('v2', ['Same', 'Remote edit', 'Footer', 'Another slide'])));
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(2, 'Local footer')), get]);
    assert.deepEqual(editor.values(), ['Later local edit', 'Same', 'Local footer']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

for (const [label, modify] of [
    ['a different merge scope', fresh => { fresh.mergeScope = 'different-deck'; }],
    ['a read-only view', fresh => { fresh.canEdit = false; }],
    ['a changed slide layout', fresh => { fresh.deck.slides[0].shapes[0].x++; }],
    ['a changed paragraph count', fresh => { fresh.deck.slides[0].shapes[0].paragraphs.pop(); }],
]) {
    test(`Slides refuses a retry for ${label}`, async t => {
        const fresh = revision('v2');
        modify(fresh);
        const editor = await openEditor(t, [revision('v1'), conflict, fresh]);
        editor.edit(0, 'Local title');
        editor.save();
        await setImmediate();

        assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get]);
        assert.equal(editor.values()[0], 'Local title');
        assert.equal(editor.byId('save-status').textContent, 'Reload required');
    });
}

test('Slides does not rebase a conflicted append or change the selection', async t => {
    const editor = await openEditor(t, [identifiedRevision('v1'), conflict], { collaboration: true });
    editor.byId('next').click();
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 2)]);
    assert.equal(editor.byId('position').value, 'Slide 2 of 3');
    assert.equal(editor.values()[0], secondSlide[1]);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides keeps placeholder text when its first save conflicts after insertion', async t => {
    const editor = await openEditor(t, [revision('v1'), withAppendedSlide(revision('v2')),
        conflict, withAppendedSlide(revision('v3'))]);
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
    editor.edit(0, 'Added slide title');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 1),
        chained(post('v2', { slide: 2, shape: -1, paragraph: 0, text: 'Added slide title' })), get]);
    assert.equal(editor.values()[0], 'Added slide title');
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides saves pending text before arranging a native object and retains paragraph Undo', async t => {
    const saved = identifiedRevision('v2', [[256, 'Local title'], secondSlide, thirdSlide]);
    const arranged = identifiedRevision('v3', [[256, 'Local title'], secondSlide, thirdSlide]);
    let finishTextSave;
    const textSave = new Promise(resolve => { finishTextSave = resolve; });
    const editor = await openEditor(t, [identifiedRevision('v1'), () => textSave, arranged], { collaboration: true });
    editor.edit(0, 'Local title');
    editor.menuAction('object-actions', 'Bring forward');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title'))]);
    assert.equal(editor.fields()[0].readOnly, true);
    assert.equal(editor.byId('slide-actions').disabled, true);
    editor.key(editor.document.querySelector('#canvas .shape'), 'Delete');
    finishTextSave(Response.json(saved));
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'bringForward', 0, { shape: 1 })]);
    assert.equal(editor.fields()[0].readOnly, false);
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
});

test('Slides saves reconciled text but requires review before applying a queued structural command', async t => {
    const remote = revision('v2', ['Title', 'Peer detail', 'Footer', 'Another slide']);
    const saved = revision('v3', ['Local title', 'Peer detail', 'Footer', 'Another slide']);
    const editor = await openEditor(t, [revision('v1'), conflict, remote, saved,
        revision('v4', ['Local title', 'Peer detail', 'Footer', 'Another slide'])]);
    editor.edit(0, 'Local title');
    editor.menuAction('object-actions', 'Send to back');
    await setImmediate();
    const posted = change(0, 'Local title');
    assert.deepEqual(editor.requests, [get, post('v1', posted), get, post('v2', posted)]);
    assert.deepEqual(editor.values(), ['Local title', 'Peer detail', 'Footer']);
    assert.match(editor.byId('message').textContent, /Review the current slide/);

    editor.menuAction('object-actions', 'Send to back');
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), postEdit('v3', 'sendToBack', 0, { shape: 1 }));
});

test('Slides uses acknowledged transform bounds and keeps text and transforms in one history', async t => {
    const undoReply = Promise.withResolvers();
    const redoReply = Promise.withResolvers();
    const withText = version => identifiedRevision(version, [[256, 'Local title'], secondSlide, thirdSlide]);
    const moved = version => {
        const data = withText(version);
        data.deck.slides[0].shapes[0].x = .99999;
        return data;
    };
    const editor = await openEditor(t, [identifiedRevision('v1'), withText('v2'),
        proof(moved('v3')), () => undoReply.promise, () => redoReply.promise], { collaboration: true });
    const { byId, document } = editor;
    editor.edit(0, 'Local title');
    const object = document.querySelector('#canvas .selectable');
    object.focus();
    editor.key(object, 'ArrowRight');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'transform', 0, { shape: 1, x: 1 })]);

    byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v3'));
    assert.equal(byId('undo').disabled, false);
    assert.equal(byId('redo').disabled, false);
    assert.equal(editor.key(object, 'z', { ctrlKey: true, repeat: true }), false);
    byId('redo').click();
    assert.equal(editor.key(object, 'z', { ctrlKey: true, shiftKey: true, repeat: true }), false);
    await setImmediate();
    assert.equal(editor.requests.length, 4);
    assert.deepEqual(editor.values(), ['Local title']);

    undoReply.resolve(Response.json(proof(withText('v4'))));
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v4'));
    assert.deepEqual(editor.values(), ['Local title']);
    redoReply.resolve(Response.json(proof(moved('v5'))));
    await setImmediate();
    assert.equal(byId('redo').disabled, true);
});

for (const [result, reply] of [
    ['a conflict', conflict],
    ['an acknowledgement for the wrong shape', () => {
        const data = identifiedRevision('v4', [[256, 'Local title'], secondSlide, thirdSlide]);
        data.deck.slides[0].shapes[0].id = 6;
        return Response.json(data);
    }],
]) test(`Slides stops structural Undo after ${result}`, async t => {
    const pending = Promise.withResolvers();
    const saved = identifiedRevision('v2', [[256, 'Local title'], secondSlide, thirdSlide]);
    const moved = identifiedRevision('v3', [[256, 'Local title'], secondSlide, thirdSlide]);
    moved.deck.slides[0].shapes[0].x = 1;
    const editor = await openEditor(t, [identifiedRevision('v1'), saved, proof(moved), () => pending.promise], { collaboration: true });
    editor.edit(0, 'Local title');
    const object = editor.document.querySelector('#canvas .selectable');
    object.focus();
    editor.key(object, 'ArrowRight');
    await setImmediate();
    editor.byId('undo').click();
    await setImmediate();
    editor.byId('undo').click();
    editor.key(object, 'y', { ctrlKey: true, repeat: true });
    pending.resolve(reply());
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'transform', 0, { shape: 1, x: 1 }),
        restore('v3')]);
    assert.deepEqual(editor.values(), ['Local title']);
    assert.equal(editor.byId('redo').disabled, true);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides keeps Enter in the current text field and saves line breaks through undo and redo', async t => {
    const text = 'First\nSecond\n';
    const editor = await openEditor(t, [revision('v1'), revision('v2', [text, 'Detail', 'Footer', 'Another slide'])]);
    const field = editor.fields()[0];
    field.focus();
    assert.equal(editor.key(field, 'Enter'), true);
    assert.equal(editor.key(field, 'Enter', { shiftKey: true }), true);
    assertSameNode(editor.document.activeElement, field);
    editor.edit(0, text);
    editor.byId('undo').click();
    assert.equal(editor.fields()[0].value, 'Title');
    editor.byId('redo').click();
    assert.equal(editor.fields()[0].parentElement.dataset.text, text);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, text))]);
    assert.equal(editor.fields()[0].value, text);
});

test('Slides activates a saved multiline placeholder in place and drags it by its new ID', async t => {
    const text = 'Title\nSecond line';
    const title = (version, id, value) => {
        const data = revision(version);
        data.deck.slides[0].shapes = [placeholderShape(-1, id, value), placeholderShape(-2)];
        return data;
    };
    const moved = title('v3', 7, text);
    moved.deck.slides[0].shapes[0].x += 10;
    const editor = await openEditor(t, [title('v1', -1, ''), title('v2', 7, text), moved]);
    const { document, requests } = editor;
    const { Event, PointerEvent } = document.defaultView;
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 100, height: 100 });
    const [field] = editor.fields();
    const box = field.closest('.shape');
    field.focus();
    field.value = text;
    field.dispatchEvent(new Event('input'));
    field.setSelectionRange(6, 9, 'backward');
    editor.save();
    await setImmediate();
    assertSameNode(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd, field.selectionDirection], [6, 9, 'backward']);
    assert.ok(box.matches('.movable[data-selected]'));
    assert.equal(canvas.querySelectorAll('[data-handle="move"]').length, 1);
    objectClick(box, { shiftKey: true });
    assertNoNode(canvas.querySelector('.object-frame'));
    const pointer = { pointerId: 1, bubbles: true, altKey: true, clientY: 10 };
    box.dispatchEvent(new PointerEvent('pointerdown', { ...pointer, clientX: 8 }));
    canvas.dispatchEvent(new PointerEvent('pointerup', { ...pointer, clientX: 18 }));
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', { ...change(0, text), shape: -1 }),
        postEdit('v2', 'transform', 0, { shape: 7, x: 17.5 })]);
});

test('Slides focuses the nearest editable paragraph on interior release and keeps edge clicks on the box', async t => {
    const data = revision('v1');
    data.deck.slides[0].shapes[0].paragraphs[2].readOnly = true;
    const editor = await openEditor(t, [data]);
    const canvas = editor.byId('canvas');
    const { PointerEvent, DOMRect } = editor.document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(0, 0, 200, 200);
    const [first, second] = editor.fields();
    first.getBoundingClientRect = () => new DOMRect(5, 15, 90, 10);
    second.getBoundingClientRect = () => new DOMRect(5, 25, 90, 10);
    const box = first.closest('.shape'), text = first.closest('.shape-text');
    for (const [target, clientY, expected] of [[text, 90, second], [text, 7, first], [box, 1, box]]) {
        const pointer = { pointerId: 1, bubbles: true, clientX: 50, clientY };
        target.dispatchEvent(new PointerEvent('pointerdown', pointer));
        assertSameNode(editor.document.activeElement, box);
        canvas.dispatchEvent(new PointerEvent('pointerup', pointer));
        assertSameNode(editor.document.activeElement, expected);
    }
    assert.deepEqual(editor.requests, [get]);
});

test('Slides snaps a moving edge or center and Alt clears the guides and snapping', async t => {
    const editor = await openEditor(t, [revision('v1')]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const { PointerEvent } = editor.document.defaultView;
    const object = canvas.querySelector('.shape');
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true,
    }));
    pointer(object, 'pointerdown', 5, 5);
    pointer(canvas, 'pointermove', 53, 17);
    assert.equal(object.style.left, '25%');
    assert.equal(canvas.querySelector('.alignment-guide[data-axis="x"]').style.left, '50%');
    editor.key(canvas, 'Alt', { altKey: true });
    assert.equal(object.style.left, '24%');
    assertNoNode(canvas.querySelector('.alignment-guide'));
    pointer(canvas, 'pointercancel', 53, 17);
    assert.equal(object.style.left, '0%');
    assert.deepEqual(editor.requests, [get]);
});

test('Slides rotation previews around the center, cancels and supports snapping plus keyboard steps', async t => {
    const revisions = [0, 90, 75].map((rotation, i) => {
        const data = revision('v' + (i + 1));
        data.deck.slides[0].shapes[0].drawing = {
            geometry: 'rect', fill: '#de5432', strokeWidth: 0, canRotate: true, rotation,
        };
        return data;
    });
    const editor = await openEditor(t, revisions);
    const canvas = editor.byId('canvas');
    const { PointerEvent } = editor.document.defaultView;
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const shape = canvas.querySelector('.shape');
    shape.getBoundingClientRect = () => ({ left: 0, top: 0, width: 100, height: 100 });
    editor.fields()[0].click();
    const handle = () => canvas.querySelector('[data-handle="rotate"]');
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true, shiftKey: true,
    }));
    pointer(handle(), 'pointerdown', 50, -30);
    pointer(canvas, 'pointermove', 127, 53);
    assert.match(shape.style.transform, /rotate\(90deg\)/);
    pointer(canvas, 'pointercancel', 127, 53);
    assert.match(shape.style.transform, /rotate\(0deg\)/);
    assert.deepEqual(editor.requests, [get]);
    pointer(handle(), 'pointerdown', 50, -30);
    pointer(canvas, 'pointerup', 127, 53);
    await setImmediate();
    editor.key(handle(), 'ArrowLeft', { shiftKey: true });
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'rotate', 0, { shape: 1, rotation: 90 }),
        postEdit('v2', 'rotate', 0, { shape: 1, rotation: 75 })]);
});

test('Slides drags and resizes in slide points and cancels a pointer gesture', async t => {
    const moved = revision('v2');
    const resized = revision('v3');
    Object.assign(moved.deck.slides[0].shapes[0], { x: 10, y: 5 });
    Object.assign(resized.deck.slides[0].shapes[0], { x: 10, y: 5, width: 60 });
    const editor = await openEditor(t, [revision('v1'), moved, resized]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const window = editor.document.defaultView;
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new window.PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true,
    }));

    pointer(canvas.querySelector('.shape'), 'pointerdown', 5, 5);
    assert.equal(canvas.querySelectorAll('.object-handle').length, 9);
    pointer(canvas, 'pointermove', 25, 15);
    assert.equal(canvas.querySelector('.shape').style.left, '10%');
    pointer(canvas, 'pointercancel', 25, 15);
    assert.equal(canvas.querySelector('.shape').style.left, '0%');
    assert.deepEqual(editor.requests, [get]);

    pointer(canvas.querySelector('.shape'), 'pointerdown', 5, 5);
    pointer(canvas, 'pointerup', 25, 15);
    await setImmediate();
    pointer(canvas.querySelector('[data-handle="e"]'), 'pointerdown', 120, 45);
    pointer(canvas, 'pointerup', 140, 45);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'transform', 0, { shape: 1, x: 10, y: 5 }),
        postEdit('v2', 'transform', 0, { shape: 1, width: 60 })]);
    assert.equal(canvas.querySelector('.shape').style.width, '60%');
    assert.equal(editor.document.activeElement.dataset.handle, 'e');
});

test('Slides keeps the dragged position and existing canvas and thumbnails through text, move and insert saves', async t => {
    const original = identifiedRevision('v1');
    delete original.presenceScope;
    const picture = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jPscAAAAASUVORK5CYII=';
    original.deck.images = [picture];
    const placedPicture = { ...shape([]), id: 8, x: 45, drawing: { image: 0 } };
    original.deck.slides[0].shapes.push(placedPicture, placeholderShape(-2));
    original.deck.slides[1].shapes.push(placedPicture);
    const textSaved = structuredClone(original);
    textSaved.version = 'v2';
    textSaved.csrfToken = 'token-v2';
    textSaved.deck.slides[0].shapes[0].paragraphs[0].text = 'Edited title';
    const moved = structuredClone(textSaved);
    moved.version = 'v3';
    moved.csrfToken = 'token-v3';
    moved.deck.slides[0].shapes[0].x = 10.00001;
    const inserted = structuredClone(moved);
    inserted.version = 'v4';
    inserted.deck.slides[0].shapes.splice(2, 0, { ...shape(['']), id: 9 });
    const pendingText = Promise.withResolvers();
    const pendingMove = Promise.withResolvers();
    const editor = await openEditor(t, [original, () => pendingText.promise, () => pendingMove.promise, inserted],
        { observeThumbnails: true });
    const { document, byId, fields, thumbnailObserver } = editor;
    const canvas = byId('canvas');
    const rail = byId('thumbnails');
    const stage = canvas.parentElement;
    const [current, nearby, offscreen] = rail.children;
    thumbnailObserver.show(nearby, true);
    const currentPicture = current.querySelector('img');
    const nearbyPicture = nearby.querySelector('img');
    const canvasPicture = canvas.querySelector('img');
    const [box] = canvas.children;
    const [field, placeholder] = fields();
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    rail.scrollTop = 34;
    stage.scrollLeft = 52;
    stage.scrollTop = 18;

    editor.edit(0, 'Edited title');
    field.setSelectionRange(1, 4, 'backward');
    const { PointerEvent } = document.defaultView;
    const pointer = (target, type, clientX) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY: 15, pointerId: 1, button: 0, altKey: true, bubbles: true, cancelable: true,
    }));
    const handle = canvas.querySelector('[data-handle="move"]');
    pointer(handle, 'pointerdown', 5);
    pointer(canvas, 'pointermove', 25);
    pointer(canvas, 'pointerup', 25);
    await setImmediate();
    assert.equal(box.style.left, '10%');
    assert.equal(handle.parentElement.style.left, '10%');
    assert.equal(current.querySelector('.shape').style.left, '0%');
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Edited title'))]);

    pendingText.resolve(Response.json(textSaved));
    await setImmediate();
    assert.equal(box.style.left, '10%');
    assert.deepEqual(editor.requests.at(-1), postEdit('v2', 'transform', 0, { shape: 1, x: 10 }));
    pendingMove.resolve(Response.json(proof(moved)));
    await setImmediate();
    assertSameNode(canvas.firstElementChild, box);
    assertSameNode(canvas.querySelector('[data-handle="move"]'), handle);
    assertSameNode(document.activeElement, handle);
    assert.equal(parseFloat(box.style.left), 10.00001);
    assert.equal(current.querySelector('.shape').style.left, box.style.left);
    assert.equal(byId('undo').disabled, false);

    byId('insert-text-box').focus();
    byId('insert-text-box').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), chained(postEdit('v3', 'insertShape', 0, { type: 'textBox' })));
    assertSameNodes([...rail.children], [current, nearby, offscreen]);
    assertSameNode(current.querySelector('img'), currentPicture);
    assertSameNode(nearby.querySelector('img'), nearbyPicture);
    assertNoNode(offscreen.querySelector('.shape'));
    assertSameNode(canvas.querySelector('img'), canvasPicture);
    assertSameNodes(fields(), [field, document.activeElement, placeholder]);
    assert.equal(document.activeElement.getAttribute('aria-label'), 'Text box 3, paragraph 1');
    assert.equal(placeholder.getAttribute('aria-label'), 'Body');
    assert.deepEqual([field.selectionStart, field.selectionEnd, field.selectionDirection], [1, 4, 'backward']);
    assert.deepEqual([rail.scrollTop, stage.scrollLeft, stage.scrollTop], [34, 52, 18]);
    const insertedField = document.activeElement;
    assert.equal(editor.key(insertedField, 'Enter'), true);
    assertSameNode(document.activeElement, insertedField);
});

test('moving past the other comparison column updates both labels without replacing either field', async t => {
    const pair = (version, x) => {
        const data = identifiedRevision(version);
        data.deck.slides[0].shapes = [
            { ...shape(['One']), placeholder: 'Content', x },
            { ...shape(['Two']), placeholder: 'Content', id: 2, x: 0.5 },
        ];
        return data;
    };
    const editor = await openEditor(t, [pair('v1', 0), proof(pair('v2', 1)), proof(pair('v3', 0))], { collaboration: true });
    const fields = editor.fields();
    const labels = () => fields.map(field => field.getAttribute('aria-label'));
    assert.deepEqual(labels(), ['Left content', 'Right content']);
    editor.key(editor.byId('canvas').querySelector('.shape'), 'ArrowRight');
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), postEdit('v1', 'transform', 0, { shape: 1, x: 1 }));
    assertSameNodes(editor.fields(), fields);
    assert.deepEqual(labels(), ['Right content', 'Left content']);
    assert.equal(editor.byId('undo').disabled, false);
    editor.byId('undo').click();
    await setImmediate();
    assertSameNodes(editor.fields(), fields);
    assert.deepEqual(labels(), ['Left content', 'Right content']);
});

test('Slides installs additional server changes returned with an object move', async t => {
    const saved = revision('v2', ['Updated title', 'Detail', 'Footer', 'Updated second slide']);
    saved.deck.slides[0].shapes[0].x = 1;
    saved.canEdit = false;
    const editor = await openEditor(t, [revision('v1'), saved]);
    const canvas = editor.byId('canvas');
    editor.key(canvas.querySelector('.shape'), 'ArrowRight');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'transform', 0, { shape: 1, x: 1 })]);
    assert.equal(canvas.querySelector('.shape').style.left, '1%');
    assert.equal(canvas.querySelector('.shape p').textContent, 'Updated title');
    assert.equal(editor.thumbnail(1), 'Updated second slide');
    assert.equal(editor.fields().length, 0);
    assert.equal(editor.byId('save-status').textContent, 'Read-only');
});
