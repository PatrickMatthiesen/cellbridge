import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, assertSameNodes } from './test-assets.mjs';
import {
    shape, revision, conflict, get, change, post, postEdit, proof, chained, restore, firstSlide,
    secondSlide, thirdSlide, identifiedRevision, openEditor, slideCommands, drawingPointer,
    isMenuItemDisabled, slideMenuItems, rightClick, objectClipboard, picture, pictureFile,
} from './slides-merge.fixture.mjs';

function objectCopyRevision(destination) {
    const data = identifiedRevision('v2');
    data.deck.slides[destination].shapes.push({ ...shape([firstSlide[1]]), id: 8, x: 12, y: 12 });
    return data;
}

for (const mode of ['toolbar', 'ctrlKey', 'metaKey', 'menu']) {
    test(`Slides duplicates a selected object using ${mode} and focuses the new object`, async t => {
        const editor = await openEditor(t, [identifiedRevision('v1'), objectCopyRevision(0)], { collaboration: true });
        const { byId, document, key, requests } = editor;
        const button = byId('duplicate-object');
        assert.equal(button.disabled, true);
        const box = byId('canvas').querySelector('.selectable');
        box.focus();
        assert.equal(button.disabled, false);
        if (mode === 'toolbar') {
            button.focus();
            button.click();
        } else if (mode === 'menu') {
            assert.equal(rightClick(box), false);
            slideMenuItems(document).get('Duplicate object').click();
        } else assert.equal(key(box, 'd', { [mode]: true }), false);
        await setImmediate();
        assert.deepEqual(requests, [get, postEdit('v1', 'copyObject', 0, { shape: 1 })]);
        const [original, copy] = byId('canvas').querySelectorAll('.selectable');
        assert.equal(original.hasAttribute('data-selected'), false);
        assert.equal(copy.hasAttribute('data-selected'), true);
        assertSameNode(document.activeElement, copy);
    });
}

for (const mode of ['menu', 'clipboard', 'html', 'palette', 'ribbon']) {
    test(`Slides copies from one slide and pastes on another using ${mode}`, async t => {
        const editor = await openEditor(t, [identifiedRevision('v1'), objectCopyRevision(1)], { collaboration: true });
        const { byId, document, requests } = editor;
        const box = byId('canvas').querySelector('.selectable');
        const destination = byId('thumbnails').children[1];
        if (mode === 'palette') {
            box.focus();
            const { command, suggested, destinations } = slideCommands(document);
            assert.ok(suggested.includes(byId('duplicate-object')));
            assert.ok(suggested.includes('object-bounds'));
            command('copy-object').run();
            destinations[1].run();
            command('deleteObject').run();
            slideCommands(document).command('paste-object').run();
        } else if (mode === 'menu') {
            rightClick(box);
            slideMenuItems(document).get('Copy').click();
            rightClick(destination);
            slideMenuItems(document).get('Paste object').click();
        } else if (mode === 'ribbon') {
            box.focus();
            assert.equal(byId('cut').disabled, true);
            assert.equal(byId('copy').disabled, false);
            byId('copy').click();
            destination.focus();
            destination.click();
            assert.equal(byId('paste').disabled, false);
            byId('paste').click();
        } else {
            const clipboard = objectClipboard();
            box.focus();
            assert.equal(clipboard.dispatch(box, 'copy'), false);
            assert.ok(clipboard.entries.get('application/x-cellbridge-slide-object'));
            assert.ok(!clipboard.entries.get('text/html').includes(firstSlide[1]));
            if (mode === 'html') clipboard.entries.delete('application/x-cellbridge-slide-object');
            destination.focus();
            destination.click();
            assert.equal(clipboard.dispatch(document.body, 'paste', { files: [pictureFile(document.defaultView)] }), false);
        }
        await setImmediate();
        assert.deepEqual(requests, [get, postEdit('v1', 'copyObject', 0, { shape: 1, target: 1 })]);
        assert.equal(byId('position').value, 'Slide 2 of 3');
        assert.deepEqual(editor.values(), [secondSlide[1], firstSlide[1]]);
        assertSameNode(document.activeElement, byId('canvas').querySelectorAll('.selectable')[1]);
        assert.ok(document.activeElement.hasAttribute('data-selected'));
    });
}

test('Slides uses the Home clipboard for a text selection and records cut and paste in Undo', async t => {
    const { document, byId, fields, requests } = await openEditor(t, [revision('v1')]);
    const window = document.defaultView;
    let text;
    window.navigator.clipboard = {
        writeText: async value => { text = value; },
        readText: async () => text,
    };
    const [field] = fields();
    field.focus();
    field.setSelectionRange(1, 4);
    field.dispatchEvent(new window.Event('select', { bubbles: true }));
    assert.equal(byId('copy').disabled, false);
    assert.equal(byId('cut').disabled, false);
    byId('copy').click();
    await setImmediate();
    assert.equal(text, 'itl');
    assert.equal(field.value, 'Title');
    byId('cut').click();
    await setImmediate();
    assert.equal(field.value, 'Te');
    assertSameNode(document.activeElement, field);
    assert.equal(byId('cut').disabled, true);
    assert.equal(byId('undo').disabled, false);
    text = 'op\r\nlin';
    byId('paste').click();
    await setImmediate();
    assert.equal(field.value, 'Top\nline');
    assert.equal(field.selectionStart, 7);
    byId('undo').click();
    assert.equal(field.value, 'Te');
    byId('undo').click();
    assert.equal(field.value, 'Title');
    assert.deepEqual([field.selectionStart, field.selectionEnd], [1, 4]);
    assert.deepEqual(requests, [get]);
});

test('Slides preserves text on denied clipboard access and ignores a late paste after navigation', async t => {
    const { document, byId, fields, requests } = await openEditor(t, [revision('v1')]);
    const window = document.defaultView;
    const [field] = fields();
    field.focus();
    field.select();
    field.dispatchEvent(new window.Event('select', { bubbles: true }));
    assert.ok(['cut', 'copy', 'paste'].every(id => byId(id).disabled));
    const pending = Promise.withResolvers();
    window.navigator.clipboard = {
        writeText: async () => { throw new Error('Permission denied'); },
        readText: () => pending.promise,
    };
    field.dispatchEvent(new window.Event('select', { bubbles: true }));
    byId('cut').click();
    await setImmediate();
    assert.equal(field.value, 'Title');
    assert.match(byId('object-command-status').textContent, /keyboard shortcut/);
    byId('paste').click();
    byId('next').click();
    pending.resolve('Wrong slide');
    await setImmediate();
    assert.equal(fields()[0].value, 'Another slide');
    byId('previous').click();
    assert.equal(fields()[0].value, 'Title');
    assert.deepEqual(requests, [get]);
});

test('Slides undoes and redoes pasted objects across saved text and formatting on the copy', async t => {
    const pasted = version => proof({ ...objectCopyRevision(1), version, csrfToken: 'token-' + version });
    const edited = pasted('v3');
    Object.assign(edited.deck.slides[1].shapes[1].paragraphs[0], { text: 'New caption', format: { bold: true } });
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [identifiedRevision('v1'), pasted('v2'), edited, () => pending.promise,
        proof(identifiedRevision('v5')), pasted('v6')], { collaboration: true });
    const { byId, requests } = editor;
    const clipboard = objectClipboard();
    const box = byId('canvas').querySelector('.selectable');
    box.focus();
    clipboard.dispatch(box, 'copy');
    byId('next').click();
    byId('canvas').focus();
    clipboard.dispatch(byId('canvas'), 'paste');
    await setImmediate();
    const copy = editor.fields()[1];
    copy.focus();
    copy.setSelectionRange(1, 4, 'backward');
    const { InputEvent } = editor.document.defaultView;
    copy.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, inputType: 'insertText' }));
    copy.value = 'New caption';
    copy.setSelectionRange(3, 3);
    copy.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
    byId('bold').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(requests.at(-1), chained(post('v2',
        { slide: 1, shape: 8, paragraph: 0, text: 'New caption', format: { bold: true } })));
    byId('undo').click();
    byId('undo').click();
    assert.equal(editor.values()[1], firstSlide[1]);
    assert.deepEqual([copy.selectionStart, copy.selectionEnd, copy.selectionDirection], [1, 4, 'backward']);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), chained(post('v3',
        { slide: 1, shape: 8, paragraph: 0, text: firstSlide[1], format: { bold: false } })));
    assert.ok(!byId('undo').disabled && !byId('redo').disabled && editor.fields()[1].readOnly);
    pending.resolve(Response.json(pasted('v4')));
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v4', 'v2'));
    assert.deepEqual(editor.values(), [secondSlide[1]]);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v5'));
    assertSameNode(byId('canvas').querySelector('[data-selected] textarea'), editor.fields()[1]);
    byId('redo').click();
    byId('redo').click();
    assert.deepEqual(editor.values(), [secondSlide[1], 'New caption']);
    assert.equal(editor.fields()[1].selectionStart, 3);
    assert.equal(byId('bold').getAttribute('aria-pressed'), 'true');
    assert.equal(byId('redo').disabled, true);
});

test('Slides restores a deleted slide and the text history on it, then redoes the deletion', async t => {
    const edited = version => identifiedRevision(version, [firstSlide, [257, 'Edited'], thirdSlide]);
    const deleted = version => proof(identifiedRevision(version, [firstSlide, thirdSlide]));
    const editor = await openEditor(t, [identifiedRevision('v1'), edited('v2'), deleted('v3'),
        proof(edited('v4')), deleted('v5')], { collaboration: true, confirm: () => assert.fail('Unexpected prompt') });
    const { byId } = editor;
    byId('next').click();
    editor.edit(0, 'Edited');
    slideCommands(editor.document).command('delete-slide').run();
    await setImmediate();
    const rail = byId('thumbnails');
    const [first, third] = rail.children;
    const thirdPreview = third.querySelector('.shape');
    assert.deepEqual(editor.values(), ['Third slide']);
    byId('undo').click();
    await setImmediate();
    assertSameNode(rail.children[0], first);
    assertSameNode(rail.children[2], third);
    assert.deepEqual(editor.values(), ['Edited']);
    byId('undo').click();
    assert.deepEqual(editor.values(), ['Second slide']);
    byId('redo').click();
    byId('redo').click();
    await setImmediate();
    assertSameNodes(rail.children, [first, third]);
    assertSameNode(third.querySelector('.shape'), thirdPreview);
    assert.deepEqual(editor.values(), ['Third slide']);
    assert.deepEqual(editor.requests, [get, post('v1', { ...change(0, 'Edited'), slide: 1 }),
        postEdit('v2', 'slideDelete', 1), restore('v3'), restore('v4')]);
});

test('Slides blocks restores during peer refresh and drops the stale proof before saving again', async t => {
    const peer = Promise.withResolvers();
    const editor = await openEditor(t, [identifiedRevision('v1'), proof(objectCopyRevision(0)), () => peer.promise,
        identifiedRevision('v4', [[256, 'Local'], secondSlide, thirdSlide])], { collaboration: true });
    const { byId, requests } = editor;
    byId('canvas').querySelector('.selectable').focus();
    byId('duplicate-object').click();
    await setImmediate();
    assert.equal(byId('undo').disabled, false);
    await editor.advance(5000, 'v3');
    assert.equal(byId('undo').disabled, true);
    editor.key(byId('canvas'), 'z', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'copyObject', 0, { shape: 1 }), get]);
    peer.resolve(Response.json(identifiedRevision('v3')));
    await setImmediate();
    assert.equal(byId('undo').disabled, true);
    editor.edit(0, 'Local');
    editor.save();
    await setImmediate();
    assert.deepEqual(requests.at(-1), post('v3', change(0, 'Local')));
});

test('Slides keeps local gestures but drops older restores after a text save resets history', async t => {
    const reset = objectCopyRevision(0);
    Object.assign(reset, { version: 'v3', csrfToken: 'token-v3', historyReset: true });
    reset.deck.slides[0].shapes[0].paragraphs[0].text = 'Updated';
    const editor = await openEditor(t, [identifiedRevision('v1'), proof(objectCopyRevision(0)), reset],
        { collaboration: true });
    const { byId } = editor;
    byId('canvas').querySelector('.selectable').focus();
    byId('duplicate-object').click();
    await setImmediate();
    editor.edit(0, 'Updated');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), chained(post('v2', change(0, 'Updated'))));
    byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide', 'First slide']);
    assert.equal(byId('undo').disabled, true);
    assert.equal(byId('redo').disabled, false);
});

test('Slides keeps only the new chain after a reset and lets editing continue after a pruned restore', async t => {
    const reset = proof(identifiedRevision('v3', [secondSlide, thirdSlide]));
    reset.historyReset = true;
    const pruned = Response.json({ error: 'The revision is no longer available.' }, { status: 410 });
    const editor = await openEditor(t, [identifiedRevision('v1'), proof(objectCopyRevision(0)), reset,
        proof({ ...objectCopyRevision(0), version: 'v4', csrfToken: 'token-v4' }), pruned], { collaboration: true });
    const { byId } = editor;
    byId('canvas').querySelector('.selectable').focus();
    byId('duplicate-object').click();
    await setImmediate();
    editor.menuAction('slide-actions', 'Delete slide');
    await setImmediate();
    byId('undo').click();
    await setImmediate();
    assert.equal(byId('undo').disabled, true);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'copyObject', 0, { shape: 1 }),
        chained(postEdit('v2', 'slideDelete', 0)), restore('v3'), restore('v4')]);
    assert.match(byId('message').textContent, /no longer available/);
    assert.equal(byId('redo').disabled, true);
    assert.equal(editor.fields()[0].readOnly, false);
    editor.edit(0, 'New branch');
    assert.equal(byId('undo').disabled, false);
});

test('Slides can paste the same object again after its own successful paste', async t => {
    const first = objectCopyRevision(1);
    const second = structuredClone(first);
    second.version = 'v3';
    second.deck.slides[2].shapes.push({ ...shape([firstSlide[1]]), id: 9 });
    const editor = await openEditor(t, [identifiedRevision('v1'), first, second], { collaboration: true });
    const { byId, requests } = editor;
    const clipboard = objectClipboard();
    const canvas = byId('canvas');
    editor.fields()[0].focus();
    canvas.focus();
    assert.equal(clipboard.dispatch(canvas, 'copy'), false);
    for (const index of [1, 2]) {
        byId('thumbnails').children[index].click();
        canvas.focus();
        // Chromium can dispatch at the collapsed selection inside the focused canvas.
        assert.equal(clipboard.dispatch(index === 1 ? canvas.querySelector('.paragraph') : canvas, 'paste'), false);
        await setImmediate();
        assert.equal(requests.length, index + 1);
        assert.deepEqual(requests.at(-1), postEdit('v' + index, 'copyObject', 0, { shape: 1, target: index }));
    }
});

test('Slides rejects stale and unrelated object clipboard markers and ignores unselected objects', async t => {
    const data = identifiedRevision('v1');
    data.deck.slides[0].shapes.push({ ...shape([]), id: 2 });
    const editor = await openEditor(t, [data, identifiedRevision('v2')], { collaboration: true });
    const { byId, key, requests } = editor;
    const [box, other] = byId('canvas').querySelectorAll('.selectable');
    const clipboard = objectClipboard();
    box.focus();
    other.focus();
    assert.equal(clipboard.dispatch(other, 'copy'), true);
    assert.equal(key(other, 'd', { ctrlKey: true }), true);
    box.focus();
    assert.equal(clipboard.dispatch(box, 'copy'), false);
    assert.equal(objectClipboard().dispatch(box, 'paste'), true);
    assert.equal(clipboard.dispatch(box, 'paste'), true);
    assert.equal(clipboard.dispatch(box, 'copy'), false);
    await editor.advance(15000, 'v2');
    assert.equal(clipboard.dispatch(byId('canvas'), 'paste'), false);
    assert.match(byId('object-command-status').textContent, /changed.*copy.*again/i);
    rightClick(byId('canvas'));
    assert.equal(isMenuItemDisabled(slideMenuItems(editor.document).get('Paste object')), true);
    assert.deepEqual(requests, [get, get]);
});

function pictureRevision(version, drawing = {}, data = 'AA==') {
    const revision = identifiedRevision(version);
    delete revision.presenceScope;
    revision.deck.images = ['data:image/png;base64,' + data];
    revision.deck.slides[0].shapes.push({
        ...shape([]), id: 2, x: 40, y: 30,
        drawing: { image: 0, rotation: 0, canEditPicture: true, altText: 'Sunrise', ...drawing },
    });
    return revision;
}

test('Slides picture tools replace immediately from selection, preserve selection and undo', async t => {
    const editor = await openEditor(t, [pictureRevision('v1'), proof(pictureRevision('v2', {}, picture)), proof(pictureRevision('v3'))]);
    const { document, byId, requests, key } = editor;
    const canvas = byId('canvas');
    const box = canvas.querySelector('img').closest('.shape');
    assert.equal(byId('picture-tools').hidden, true);
    box.click();
    assert.equal(byId('picture-tools').hidden, false);
    key(box, 'Enter');
    assertSameNode(document.activeElement, byId('replace-image'));
    const commands = slideCommands(document);
    for (const id of ['replace-image', 'picture-crop', 'picture-alt']) assert.ok(commands.command(id));
    const input = byId('image-file');
    let opens = 0;
    input.addEventListener('click', () => opens++);
    byId('replace-image').click();
    assert.equal(opens, 1);
    Object.defineProperty(input, 'files', { value: [pictureFile(document.defaultView)] });
    input.dispatchEvent(new document.defaultView.Event('change'));
    for (let i = 0; i < 8 && requests.length < 2; i++) await setImmediate();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'replaceImage', 0, { shape: 2, data: picture })]);
    assert.equal(canvas.querySelector('[data-selected] img').src, 'data:image/png;base64,' + picture);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v2'));
    assert.equal(canvas.querySelector('[data-selected] img').alt, 'Sunrise');
    assert.equal(canvas.querySelector('[data-selected] img').src, 'data:image/png;base64,AA==');
});

test('Slides picture crop previews pointer and keyboard edits, keeps signed margins and resets', async t => {
    const initial = { left: .1, top: -.1, right: .15, bottom: 0 };
    const crop = { ...initial, left: .3, right: .16 };
    const editor = await openEditor(t, [pictureRevision('v1', { crop: initial }),
        proof(pictureRevision('v2', { crop })), proof(pictureRevision('v3'))]);
    const { document, byId, key, requests } = editor;
    const canvas = byId('canvas');
    const pointer = drawingPointer(editor);
    const box = canvas.querySelector('img').closest('.shape');
    assert.equal(rightClick(box), false);
    const menu = slideMenuItems(document);
    for (const label of ['Replace picture', 'Crop picture', 'Picture alt text']) assert.ok(menu.has(label));
    menu.get('Crop picture').click();
    const layer = canvas.querySelector('.picture-crop');
    const left = layer.querySelector('[data-crop="left"]');
    const right = layer.querySelector('[data-crop="right"]');
    assertSameNode(document.activeElement, left);
    pointer('pointerdown', 100, 50, 1, left);
    pointer('pointermove', 260, 50, 1, layer);
    assert.equal(layer.querySelector('.picture-crop-window').style.left, '30%');
    assert.equal(byId('save-status').textContent, 'Draft');
    pointer('pointercancel', 260, 50, 1, layer);
    assert.equal(byId('save-status').textContent, 'Saved');
    pointer('pointerdown', 100, 50, 1, left);
    pointer('pointerup', 260, 50, 1, layer);
    key(right, 'ArrowLeft');
    assert.match(right.getAttribute('aria-label'), /16%/);
    assert.equal(requests.length, 1);
    assert.ok(parseFloat(byId('picture-preview').querySelector('img').style.width) > 180);
    key(right, 'Enter');
    await setImmediate();
    assert.deepEqual(requests.at(-1), postEdit('v1', 'pictureCrop', 0, { shape: 2, crop }));
    assertNoNode(canvas.querySelector('.picture-crop'));
    assert.equal(byId('save-status').textContent, 'Saved');
    byId('picture-crop').click();
    byId('picture-reset').click();
    byId('save').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), chained(postEdit('v2', 'pictureCrop', 0, {
        shape: 2, crop: { left: 0, top: 0, right: 0, bottom: 0 },
    })));
    assert.ok(canvas.querySelector('[data-selected] img'));
});

test('Slides picture alt text is searchable, cancellable, bounded and clearable', async t => {
    const editor = await openEditor(t, [pictureRevision('v1'), proof(pictureRevision('v2', { altText: null }))]);
    const { document, byId, input, key, requests } = editor;
    const canvas = byId('canvas');
    const box = canvas.querySelector('img').closest('.shape');
    assert.equal(box.querySelector('img').alt, 'Sunrise');
    byId('find').click();
    input('find-text', 'sunrise');
    assert.ok(box.hasAttribute('data-find-match'));
    byId('find-close').click();
    box.click();
    slideCommands(document).command('picture-alt').run();
    const field = byId('picture-alt-text');
    assertSameNode(document.activeElement, field);
    assert.equal(field.value, 'Sunrise');
    input(field.id, 'x'.repeat(1001));
    assert.equal(byId('picture-apply').disabled, true);
    key(field, 'Escape');
    assert.equal(requests.length, 1);
    assertSameNode(document.activeElement, box);
    byId('picture-alt').click();
    input(field.id, '');
    key(field, 's', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'pictureAlt', 0, { shape: 2, text: '' })]);
    assert.equal(canvas.querySelector('[data-selected] img').alt, '');
});

test('Slides picture edits cannot follow a different selection or write a blocked picture', async t => {
    const data = pictureRevision('v1');
    data.deck.slides[0].shapes.push({ ...shape([]), id: 3, drawing: { image: 0 } });
    const { byId, document, requests, input } = await openEditor(t, [data]);
    const [, editable, blocked] = byId('canvas').querySelectorAll('.selectable');
    editable.click();
    const command = slideCommands(document).command('picture-alt');
    byId('replace-image').click();
    blocked.click();
    command.run();
    assert.equal(byId('picture-tools').hidden, true);
    assert.equal(slideCommands(document).command('picture-crop'), undefined);
    const file = byId('image-file');
    Object.defineProperty(file, 'files', { value: [pictureFile(document.defaultView)] });
    file.dispatchEvent(new document.defaultView.Event('change'));
    await setImmediate();
    editable.click();
    byId('picture-alt').click();
    input('picture-alt-text', 'A sunset');
    blocked.click();
    assert.equal(byId('picture-apply').disabled, true);
    byId('picture-resume').click();
    assert.equal(byId('picture-alt-text').value, 'A sunset');
    assert.equal(byId('picture-apply').disabled, false);
    byId('picture-cancel').click();
    assert.deepEqual(requests, [get]);
});

test('Slides picture replacement discards a late file read after the selection changes', async t => {
    const { document, byId, requests } = await openEditor(t, [pictureRevision('v1')]);
    const window = document.defaultView;
    let finish;
    window.FileReader = class {
        readAsDataURL() {
            this.result = 'data:image/png;base64,' + picture;
            finish = () => this.onload();
        }
    };
    const [text, box] = byId('canvas').querySelectorAll('.selectable');
    box.click();
    byId('replace-image').click();
    const file = byId('image-file');
    Object.defineProperty(file, 'files', { value: [pictureFile(window)] });
    file.dispatchEvent(new window.Event('change'));
    text.click();
    box.click();
    finish();
    await setImmediate();
    assert.deepEqual(requests, [get]);
    assert.equal(byId('picture-tools').hidden, false);
});

test('Slides picture draft keeps alt text available to copy across a pending peer update', async t => {
    const initial = { ...pictureRevision('v1'), presenceScope: 'presence-deck' };
    const editor = await openEditor(t, [initial], { collaboration: true });
    const { byId, requests, input } = editor;
    byId('canvas').querySelector('img').closest('.shape').click();
    byId('picture-alt').click();
    input('picture-alt-text', 'Two birds at sunrise');
    await editor.advance(5000, 'v2');
    assert.equal(byId('picture-alt-text').value, 'Two birds at sunrise');
    assert.equal(byId('picture-alt-text').readOnly, true);
    assert.equal(byId('picture-apply').disabled, true);
    assert.equal(byId('save').disabled, true);
    editor.save();
    await setImmediate();
    assert.deepEqual(requests, [get]);
});

test('Slides picture crop respects rotation and flip, clamps, and recovers after a conflict', async t => {
    const editor = await openEditor(t, [pictureRevision('v1', { rotation: 90, flipHorizontal: true }), conflict()]);
    const { byId, document, requests } = editor;
    const canvas = byId('canvas');
    const pointer = drawingPointer(editor);
    canvas.querySelector('img').closest('.shape').click();
    byId('picture-crop').click();
    const layer = canvas.querySelector('.picture-crop');
    pointer('pointerdown', 150, 100, 1, layer.querySelector('[data-crop="left"]'));
    pointer('pointerup', 150, -800, 1, layer);
    byId('picture-apply').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), postEdit('v1', 'pictureCrop', 0, {
        shape: 2, crop: { left: .99999, top: 0, right: 0, bottom: 0 },
    }));
    assert.equal(byId('picture-apply').disabled, true);
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /left: 0.99999/);
    assert.equal(local.value.match(/Picture crop/g).length, 1);
    assert.match(original.value, /left: 0/);
});

function dragFile(target, type, transfer) {
    const { MouseEvent } = target.ownerDocument.defaultView;
    const event = new MouseEvent(type, { bubbles: true, cancelable: true, clientX: 120, clientY: 80 });
    event.dataTransfer = transfer;
    return target.dispatchEvent(event);
}

for (const mode of ['clipboard item', 'clipboard file', 'drop', 'ribbon paste']) {
    test(`Slides inserts a picture on the active slide from a ${mode} and supports Undo`, async t => {
        const [current, saved, undone] = [revision('v1'), proof(revision('v2')), proof(revision('v3'))];
        for (const data of [current, saved, undone]) {
            data.deck.slides.forEach((slide, index) => slide.slideId = 256 + index);
        }
        const position = mode === 'drop' ? { x: 25, y: 30 } : {};
        saved.deck.images = ['data:image/png;base64,' + picture];
        saved.deck.slides[1].shapes.push({ ...shape([]), id: 2, drawing: { image: 0 }, ...position });
        const editor = await openEditor(t, [current, saved, undone]);
        const { document, byId, requests } = editor;
        const window = document.defaultView;
        const canvas = byId('canvas');
        const file = pictureFile(window);
        if (mode === 'ribbon paste') {
            // A later copy from another application supersedes the local object.
            const box = canvas.querySelector('.selectable');
            box.focus();
            assert.equal(objectClipboard().dispatch(box, 'copy'), false);
        }
        byId('next').click();
        canvas.focus();
        if (mode === 'drop') {
            canvas.getBoundingClientRect = () => new window.DOMRect(20, 20, 400, 200);
            const transfer = { types: ['Files'], files: [] };
            assert.equal(dragFile(canvas, 'dragover', transfer), false);
            assert.equal(transfer.dropEffect, 'copy');
            transfer.files = [file];
            assert.equal(dragFile(editor.fields()[0], 'drop', transfer), false);
        } else if (mode === 'ribbon paste') {
            window.navigator.clipboard = {
                read: async () => [{ types: ['image/png'], getType: async type => type === 'image/png' && file }],
            };
            canvas.dispatchEvent(new window.Event('focusin', { bubbles: true }));
            assert.equal(byId('paste').disabled, false);
            byId('paste').click();
        } else {
            const transfer = mode === 'clipboard item' ? { items: [{ kind: 'file', getAsFile: () => file }] } : { files: [file] };
            assert.equal(objectClipboard().dispatch(document.body, 'paste', transfer), false);
        }
        for (let i = 0; i < 8 && requests.length < 2; i++) await setImmediate();
        await setImmediate();
        assert.deepEqual(requests, [get, postEdit('v1', 'insertImage', 1, { data: picture, ...position })]);
        assert.equal(canvas.querySelector('[data-selected] img').src, saved.deck.images[0]);
        byId('undo').click();
        await setImmediate();
        assert.deepEqual(requests.at(-1), restore('v2'));
        assertNoNode(canvas.querySelector('img'));
    });
}

test('Slides leaves text paste and drag alone and rejects unsupported or oversized pictures', async t => {
    const editor = await openEditor(t, [revision('v1')]);
    const { byId, document, requests } = editor;
    const window = document.defaultView;
    const canvas = byId('canvas');
    const clipboard = objectClipboard();
    clipboard.entries.set('text/plain', 'Text');
    assert.equal(clipboard.dispatch(editor.fields()[0], 'paste', { files: [pictureFile(window)] }), true);
    assert.equal(clipboard.dispatch(canvas, 'paste'), true);
    assert.equal(dragFile(canvas, 'dragover', { types: ['text/plain'] }), true);
    assert.equal(dragFile(canvas, 'drop', { types: ['text/plain'] }), true);
    const unsupported = new window.File(['GIF89a'], 'picture.gif', { type: 'image/gif' });
    assert.equal(clipboard.dispatch(canvas, 'paste', { files: [unsupported] }), false);
    assert.equal(byId('notice').hidden, false);
    assert.match(byId('message').textContent, /PNG or JPEG/);
    byId('notice').hidden = true;
    const oversized = new window.File([new Uint8Array(1500000)], 'large.png', { type: 'image/png' });
    assert.equal(dragFile(canvas, 'drop', { files: [oversized] }), false);
    assert.equal(byId('notice').hidden, false);
    assert.match(byId('message').textContent, /1.4 MiB/);
    assert.deepEqual(requests, [get]);
});

test('Slides blocks file navigation on a read-only canvas and never inserts there', async t => {
    const editor = await openEditor(t, [{ ...revision('v1'), canWrite: false }], { status: 'Read-only' });
    const canvas = editor.byId('canvas');
    const transfer = { types: ['Files'], files: [pictureFile(editor.document.defaultView)] };
    assert.equal(dragFile(canvas, 'dragover', transfer), false);
    assert.equal(transfer.dropEffect, 'none');
    assert.equal(dragFile(canvas, 'drop', transfer), false);
    objectClipboard().dispatch(canvas, 'paste', transfer);
    await setImmediate();
    assert.deepEqual(editor.requests, [get]);
});

test('Slides discards a pasted picture if the user switches slides while it loads', async t => {
    const editor = await openEditor(t, [revision('v1')]);
    const { byId, document, requests } = editor;
    const window = document.defaultView;
    const file = pictureFile(window);
    assert.equal(objectClipboard().dispatch(byId('canvas'), 'paste', { files: [file] }), false);
    byId('next').click();
    for (let i = 0; i < 8 && byId('insert-image').disabled; i++) await setImmediate();
    assert.equal(byId('insert-image').disabled, false);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.deepEqual(requests, [get]);
});
