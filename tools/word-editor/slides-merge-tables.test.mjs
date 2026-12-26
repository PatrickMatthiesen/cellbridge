import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, assertSameNodes } from './test-assets.mjs';
import {
    shape, revision, conflict, get, change, post, postEdit, proof, chained, restore, presenceRevision,
    groupedRevision, firstSlide, secondSlide, thirdSlide, identifiedRevision, openEditor, slideCommands,
    chartPointRevision, unloadBlocked, openPointChart, objectClick, isMenuItemDisabled, openSlideMenu,
    slideMenuItems, assertGroupedArrangeMenu, rightClick, objectClipboard, picture, pictureFile,
    tableDraftRevision, sizedTable,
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

test('Slides restores paint without losing a draft or the text selection, and respects a read-only result', async t => {
    const painted = version => {
        const data = proof(identifiedRevision(version));
        data.deck.slides[0].background = '#ABCDEF';
        return data;
    };
    const editor = await openEditor(t, [identifiedRevision('v1'), painted('v2'),
        proof(identifiedRevision('v3')), { ...painted('v4'), canEdit: false }], { collaboration: true });
    const { byId, document } = editor;
    editor.menuAction('slide-actions', 'Slide background…');
    editor.input('slide-paint-hex', '#abcdef');
    byId('slide-paint-tools').querySelector('.editor-color-custom button').click();
    await setImmediate();
    editor.menuAction('slide-actions', 'Slide background…');
    editor.input('slide-paint-hex', '#123456');
    byId('undo').click();
    await setImmediate();
    assert.equal(editor.requests.length, 2);
    assert.equal(byId('slide-paint-hex').value, '#123456');
    byId('slide-paint-close').click();
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(1, 4, 'backward');
    editor.key(field, 'z', { ctrlKey: true });
    await setImmediate();
    const [restored] = editor.fields();
    assertSameNode(document.activeElement, restored);
    assert.deepEqual([restored.selectionStart, restored.selectionEnd, restored.selectionDirection], [1, 4, 'backward']);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'background', 0, { color: '#ABCDEF' }),
        restore('v2'), restore('v3')]);
    assert.ok(byId('undo').disabled && byId('redo').disabled);
    assert.equal(byId('save-status').textContent, 'Read-only');
});

function roundedRevision(version, cornerRadius) {
    const data = presenceRevision(version);
    data.deck.slides[0].shapes[0].drawing = {
        geometry: 'roundRect', fill: '#112233', strokeWidth: 0, cornerRadius,
    };
    return data;
}

test('Slides previews the corner handle, cancels cleanly and saves the radius on release', async t => {
    const initial = roundedRevision('v1', 10), saved = roundedRevision('v2', 30);
    const editor = await openEditor(t, [initial, saved], { collaboration: true });
    const canvas = editor.byId('canvas');
    const { Event, PointerEvent } = editor.document.defaultView;
    editor.fields()[0].click();
    const selector = '[data-handle="radius"]';
    const handle = canvas.querySelector(selector);
    const rect = canvas.querySelector('.shape-drawing > rect');
    const pointer = type => handle.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerId: 1 }));
    for (const cancel of ['pointercancel', 'lostpointercapture', 'blur', 'window blur', 'Escape']) {
        handle.focus();
        pointer('pointerdown');
        handle.value = '30';
        handle.dispatchEvent(new Event('input'));
        assert.equal(rect.getAttribute('rx'), '15');
        if (cancel === 'Escape') editor.key(handle, cancel);
        else if (cancel === 'blur') handle.blur();
        else if (cancel === 'window blur') editor.document.defaultView.dispatchEvent(new Event('blur'));
        else pointer(cancel);
        assert.equal(rect.getAttribute('rx'), '5');
        assert.equal(handle.value, '10');
        assert.deepEqual(editor.requests, [get]);
    }
    pointer('pointerdown');
    handle.value = '30';
    handle.dispatchEvent(new Event('input'));
    pointer('pointerup');
    pointer('lostpointercapture');
    handle.dispatchEvent(new Event('change'));
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'cornerRadius', 0, { shape: 1, cornerRadius: 30 })]);
    assert.equal(canvas.querySelector(selector).value, '30');
});

for (const end of ['pointerup', 'lostpointercapture']) {
    test(`Slides defers a peer refresh during a radius drag until ${end}`, async t => {
        const editor = await openEditor(t, [roundedRevision('v1', 10), roundedRevision('v2', 20)], { collaboration: true });
        const { PointerEvent, Event } = editor.document.defaultView;
        editor.fields()[0].click();
        const handle = editor.byId('canvas').querySelector('[data-handle="radius"]');
        const pointer = type => handle.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerId: 1 }));
        pointer('pointerdown');
        handle.value = '30';
        handle.dispatchEvent(new Event('input'));
        await editor.advance(5000, 'v2');
        assert.deepEqual(editor.requests, [get]);
        assert.ok(handle.isConnected);
        assert.equal(handle.value, '30');
        pointer(end);
        await setImmediate();
        assert.equal(handle.value, '10');
        if (end === 'pointerup') assert.match(editor.byId('message').textContent, /presentation changed/i);
        await editor.advance(5000);
        assert.equal(editor.snapshot().version, 'v2');
        assert.deepEqual(editor.requests, [get, get]);
    });
}

test('Slides anchors colors to objects and slides and submits fill, outline and background edits', async t => {
    const data = revision('v1');
    const [slide] = data.deck.slides;
    slide.background = '#bbccdd';
    data.deck.slides[1].background = '#AABBCC';
    slide.shapes[0].drawing = { geometry: 'rect', fill: '#112233', stroke: '#778899', strokeWidth: 1 };
    const revisions = [data];
    for (const [field, value] of [['fill', '#107349'], ['fill', null], ['stroke', '#107349'], ['stroke', null],
        ['background', '#107349'], ['background', null]]) {
        const next = structuredClone(revisions.at(-1));
        next.version = 'v' + (revisions.length + 1);
        next.csrfToken = 'token-' + next.version;
        const [slide] = next.deck.slides;
        (field === 'background' ? slide : slide.shapes[0].drawing)[field] = value;
        revisions.push(next);
    }
    const editor = await openEditor(t, revisions);
    const { byId, document, requests } = editor;
    const panel = byId('slide-paint-tools');
    const expected = [get];
    for (const [label, kind, color, reset] of [
        ['Shape fill', 'shapeFill', '#112233', 'No fill'],
        ['Shape outline', 'shapeOutline', '#778899', 'No outline'],
        ['Slide background', 'background', '#bbccdd', 'Reset background'],
    ]) {
        for (const clear of [false, true]) {
            const anchor = kind === 'background' ? byId('thumbnails').firstElementChild : byId('canvas').querySelector('.selectable');
            anchor.getBoundingClientRect = () => ({ top: 100, bottom: 150, left: 100, right: 180 });
            rightClick(anchor);
            const tool = document.querySelector(`[data-slide-paint="${kind}"]`);
            assert.equal(tool.disabled, false);
            if (clear) {
                editor.key(document.activeElement, 'Escape');
                tool.click();
                assert.equal(tool.getAttribute('aria-expanded'), 'true');
            } else {
                slideMenuItems(document).get(label + '…').click();
                assert.equal(panel.style.left, '185px');
            }
            assert.ok(panel.open && panel.hasAttribute('data-editor-panel'));
            assert.ok(document.activeElement.matches('.editor-color-swatch'));
            assert.equal(byId('slide-paint-label').textContent, label);
            assert.equal(byId('slide-paint-hex').value.toLowerCase(), clear ? '#107349' : color);
            assert.equal(byId('slide-paint-reset').textContent, reset);
            const recent = [...panel.querySelectorAll('[aria-label="Recent colors"] [data-color]')].map(b => b.dataset.color);
            if (kind === 'background') {
                assert.deepEqual(recent, clear ? ['#107349', '#aabbcc'] : ['#107349', '#bbccdd', '#aabbcc']);
            } else assert.ok(!recent.includes('#aabbcc'));
            if (clear) byId('slide-paint-reset').click();
            else panel.querySelector('[data-color="#107349"]').click();
            assert.equal(tool.getAttribute('aria-expanded'), 'false');
            await setImmediate();
            expected.push(postEdit('v' + expected.length, kind, 0,
                { ...(kind !== 'background' && { shape: 1 }), color: clear ? 'none' : '#107349' }));
            assert.deepEqual(requests, expected);
            assert.equal(panel.open, false);
        }
    }
});

function artworkRevision(version, drawing) {
    const data = proof(revision(version));
    data.deck.slides = [{ slideId: 256, shapes: [{ ...shape([]), drawing: { geometry: 'rect', rotation: 0, ...drawing } }] }];
    return data;
}

test('Slides gradient edits preserve ordered stops and alpha, preview, undo and switch to solid', async t => {
    const gradient = { angle: 12.5, scaled: true, stops: [
        { offset: 0, color: '#123456' }, { offset: .12345, color: '#00ff0080' }, { offset: 1, color: '#12345640' },
    ] };
    const changed = { angle: 315, scaled: false, stops: [
        gradient.stops[0], { offset: .32123, color: '#10734980' }, gradient.stops[2],
    ] };
    const before = { canEditGradient: true, gradient };
    const editor = await openEditor(t, [artworkRevision('v1', before),
        artworkRevision('v2', { ...before, gradient: changed }), artworkRevision('v3', before),
        artworkRevision('v4', { canEditGradient: true, fill: '#2058AE' })]);
    const { document, byId, requests, input, controlValue } = editor;
    const fill = document.querySelector('[data-slide-paint="shapeFill"]');
    const stop = root => byId(root).querySelectorAll('.shape-drawing stop')[1];
    rightClick(byId('canvas').querySelector('.shape'));
    slideMenuItems(document).get('Shape fill…').click();
    assertSameNode(document.activeElement, byId('gradient-angle'));
    assert.equal(byId('gradient-angle').value, '12.5');
    assert.equal(byId('gradient-stop').length, 3);
    controlValue('gradient-stop', '1');
    assert.equal(byId('gradient-position').value, '12.345');
    assert.equal(byId('gradient-opacity').value, '50.2');
    assert.equal(unloadBlocked(editor), false);
    byId('gradient-color').click();
    byId('editor-color-palette').querySelector('[data-color="#107349"]').click();
    assert.equal(stop('canvas').getAttribute('stop-color'), '#10734980');
    assert.equal(stop('thumbnails').getAttribute('stop-color'), '#00ff0080');
    input('gradient-position', '32.123');
    input('gradient-angle', '315');
    byId('gradient-scaled').click();
    assert.equal(unloadBlocked(editor), true);
    byId('gradient-apply').click();
    await setImmediate();
    assert.equal(stop('thumbnails').getAttribute('offset'), '0.32123');
    byId('undo').click();
    await setImmediate();
    assert.equal(stop('canvas').getAttribute('stop-color'), '#00ff0080');
    byId('canvas').querySelector('.shape').click();
    fill.click();
    byId('slide-fill-solid').click();
    byId('slide-paint-palette').querySelector('[data-color="#2058ae"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get,
        chained(postEdit('v1', 'shapeGradient', 0, { slideId: 256, shape: 1, gradient: changed })),
        restore('v2'), chained(postEdit('v3', 'shapeFill', 0, { shape: 1, color: '#2058AE' }))]);
});

test('Slides gradient drafts guard invalid fields, stop count and selection changes and cancel the preview', async t => {
    const data = artworkRevision('v1', { canEditGradient: true, fill: '#204060' });
    data.deck.slides[0].shapes.push({ ...shape([]), id: 2 });
    const editor = await openEditor(t, [data]);
    const { byId, document, input, requests, key } = editor;
    const [first, second] = byId('canvas').querySelectorAll('.shape');
    first.focus();
    slideCommands(document).command('shape-gradient').run();
    assert.equal(byId('gradient-color').value, '#204060');
    assert.equal(byId('gradient-remove').disabled, true);
    byId('gradient-add').click();
    assert.equal(byId('gradient-position').value, '50');
    input('gradient-opacity', '25');
    assert.match(first.querySelectorAll('stop')[1].getAttribute('stop-color'), /40$/);
    byId('gradient-remove').click();
    assert.equal(byId('gradient-stop').length, 2);
    for (let n = 2; n < 32; n++) byId('gradient-add').click();
    assert.equal(byId('gradient-add').disabled, true);
    assert.equal(byId('gradient-stop').length, 32);
    for (const [field, value] of [['position', '100'], ['angle', '360'], ['opacity', '-1']]) {
        const id = 'gradient-' + field;
        const previous = byId(id).value;
        input(id, value);
        assert.equal(byId('gradient-apply').disabled, true);
        assert.ok(byId('gradient-error').textContent);
        input(id, previous);
    }
    second.click();
    assert.equal(byId('slide-paint-tools').open, true);
    byId('gradient-apply').click();
    assert.match(byId('object-command-status').textContent, /selection changed/i);
    key(byId('gradient-angle'), 'Escape');
    assert.equal(unloadBlocked(editor), false);
    assertNoNode(first.querySelector('linearGradient'));
    assert.deepEqual(requests, [get]);
});

test('Slides gradient and flip permissions can target a group member without unlocking other actions', async t => {
    const data = artworkRevision('v1', { canFlip: true, canEditGradient: true, fill: '#112233' });
    const member = data.deck.slides[0].shapes[0];
    Object.assign(member, { groupPath: [8], groupMatrix: { a: 1, b: 0, c: 0, d: 1 } });
    data.deck.slides[0].shapes.push({ ...member, id: 2, drawing: { geometry: 'rect', fill: '#AABBCC' } });
    const { document, byId, requests } = await openEditor(t, [data]);
    const [editable, locked] = byId('canvas').querySelectorAll('.shape');
    assert.equal(locked.classList.contains('selectable'), false);
    editable.click();
    assertNoNode(byId('canvas').querySelector('.object-handle'));
    byId('object-actions').click();
    const items = slideMenuItems(document);
    assert.deepEqual([...items.keys()], ['Shape fill…', 'Flip horizontal', 'Flip vertical']);
    items.get('Shape fill…').click();
    assert.equal(byId('slide-fill-modes').hidden, true);
    assert.equal(byId('slide-gradient').hidden, false);
    byId('gradient-cancel').click();
    assert.deepEqual(requests, [get]);
});

test('Slides flip commands toggle each axis by slide ID from menus and search, respecting capabilities', async t => {
    const first = { canFlip: true, fill: '#204060' };
    const flipped = { ...first, flipHorizontal: true };
    const editor = await openEditor(t, [artworkRevision('v1', first), artworkRevision('v2', flipped),
        artworkRevision('v3', { ...flipped, flipVertical: true }),
        artworkRevision('v4', { gradient: { angle: 0, scaled: false,
            stops: [{ offset: 0, color: '#000000' }, { offset: 1, color: '#FFFFFF' }] } })]);
    const { document, requests, byId } = editor;
    const box = () => byId('canvas').querySelector('.shape');
    box().focus();
    assert.equal(slideCommands(document).command('shape-gradient'), undefined);
    assert.ok(editor.menuAction('object-actions', 'Flip horizontal'));
    await setImmediate();
    assert.match(box().style.transform, /scale\(-1, 1\)/);
    slideCommands(document).command('flip-vertical').run();
    await setImmediate();
    assert.match(box().style.transform, /scale\(-1, -1\)/);
    rightClick(box());
    slideMenuItems(document).get('Flip horizontal').click();
    await setImmediate();
    rightClick(box());
    assert.equal(slideMenuItems(document).has('Flip vertical'), false);
    assert.equal(slideCommands(document).command('flip-horizontal'), undefined);
    assert.equal(document.querySelector('[data-slide-paint="shapeFill"]').disabled, true);
    assert.deepEqual(requests, [get, ...['horizontal', 'vertical', 'horizontal'].map((type, i) =>
        chained(postEdit('v' + (i + 1), 'flip', 0, { shape: 1, slideId: 256, type })))]);
});

test('Slides closes clean panels without redirecting outside focus and opens cell text on the slide', async t => {
    const editor = await openEditor(t, [tableDraftRevision('v1')]);
    const { byId, document, key, requests } = editor;
    for (const [tab, trigger, menuItem, id, field] of [
        ['Home', 'insert-shape', 'Customize shape…', 'shape-dialog', 'shape-type'],
        ['Insert', 'insert-table', null, 'table-dialog', 'table-rows'],
        ['Home', 'slide-actions', 'Slide background…', 'slide-paint-tools', '.editor-color-swatch'],
    ]) {
        const ribbon = document.defaultView.CellBridgeRibbon;
        ribbon.select(tab);
        const anchor = ribbon.anchor(byId(trigger));
        const open = () => {
            anchor.click();
            if (menuItem) slideMenuItems(document).get(menuItem).click();
        };
        const panel = byId(id);
        anchor.getBoundingClientRect = () => ({ top: 60, bottom: 92, left: 90, right: 150 });
        open();
        assertNoNode(anchor.closest('[hidden]'));
        assert.ok(panel.open && panel.hasAttribute('data-editor-panel'));
        assert.equal(panel.style.top, '97px');
        const focused = field.startsWith('.') ? panel.querySelector(field) : byId(field);
        assertSameNode(document.activeElement, focused);
        key(focused, 'Escape');
        assert.equal(panel.open, false);
        assertSameNode(document.activeElement, byId('canvas'));
        open();
        byId('next').focus();
        assert.equal(panel.open, false);
        assertSameNode(document.activeElement, byId('next'));
    }
    const first = byId('canvas').querySelector('td');
    rightClick(first);
    slideMenuItems(document).get('Edit cell').click();
    assertSameNode(byId('cell-text').parentElement, first);
    assertSameNode(document.activeElement, byId('cell-text'));
    editor.input('cell-text', 'Keep my draft');
    key(byId('cell-text'), 'Escape');
    assertNoNode(byId('cell-text'));
    assert.equal(first.textContent, 'First');
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(requests, [get]);
});

test('Slides keeps pending color and size edits off a newly selected object', async t => {
    const data = revision('v1');
    data.deck.slides[0].shapes.push({ ...shape([]), id: 2 });
    const editor = await openEditor(t, [data]);
    const { byId, document, key, requests } = editor;
    const [first, second] = byId('canvas').querySelectorAll('.selectable');
    rightClick(first);
    slideMenuItems(document).get('Shape fill…').click();
    editor.input('slide-paint-hex', '#abc123');
    second.click();
    assert.ok(byId('slide-paint-tools').open);
    assert.equal(unloadBlocked(editor), true);
    byId('slide-paint-tools').querySelector('.editor-color-custom button').click();
    assert.match(byId('object-command-status').textContent, /selection changed/i);
    assert.equal(byId('slide-paint-hex').value, '#abc123');
    key(byId('slide-paint-hex'), 'Escape');
    assert.equal(unloadBlocked(editor), false);
    rightClick(first);
    slideMenuItems(document).get('Size and position').click();
    const bounds = byId('object-bounds-dialog');
    bounds.querySelector('[name="width"]').value = '35';
    second.click();
    bounds.querySelector('[value="apply"]').click();
    assert.ok(bounds.open);
    assert.match(bounds.querySelector('.dialog-error').textContent, /selection changed/i);
    assert.deepEqual(requests, [get]);
});

test('Slides rejects chart and insert panel submissions after switching slides', async t => {
    const editor = await openEditor(t, [chartPointRevision('v1')]);
    const { byId, requests } = editor;
    openPointChart(editor).querySelector('button').click();
    const chart = byId('chart-pane');
    assert.equal(chart.hidden, false);
    editor.input('chart-point-value', '1');
    byId('previous').click();
    editor.key(editor.byId('chart-point-value'), 'Enter');
    assert.equal(chart.hidden, false);
    assert.match(byId('chart-point-status').textContent, /original chart/);
    assert.equal(byId('chart-point-value').value, '1');
    byId('chart-point-cancel').click();
    assert.equal(chart.hidden, true);
    byId('insert-table').click();
    editor.input('table-rows', '7');
    byId('previous').click();
    const table = byId('table-dialog');
    table.querySelector('[value="apply"]').click();
    assert.ok(table.open);
    assert.equal(byId('table-rows').value, '7');
    assert.match(table.querySelector('.dialog-error').textContent, /selection changed/i);
    assert.deepEqual(requests, [get]);
});

test('Slides leaves context-menu and duplication shortcuts native inside slide text', async t => {
    const editor = await openEditor(t, [identifiedRevision('v1')], { collaboration: true });
    const [field] = editor.fields();
    const clipboard = objectClipboard();
    const box = field.closest('.selectable');
    box.focus();
    assert.equal(clipboard.dispatch(box, 'copy'), false);
    field.focus();
    field.setSelectionRange(0, 5);
    assert.equal(clipboard.dispatch(field, 'paste'), true);
    assert.equal(clipboard.dispatch(field, 'copy'), true);
    assert.equal(clipboard.dispatch(box, 'paste'), true);
    assert.equal(rightClick(field), true);
    assert.equal(editor.key(field, 'F10', { shiftKey: true }), true);
    assert.equal(editor.key(field, 'ContextMenu'), true);
    assert.equal(editor.key(field, 'd', { ctrlKey: true }), true);
    assert.equal(editor.key(field, 'd', { metaKey: true }), true);
    assert.equal(openSlideMenu(editor.document), undefined);
    assertSameNode(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [0, 5]);
    assert.deepEqual(editor.requests, [get]);
});

for (const canResize of [true, false]) {
    test(`Slides opens grouped shape actions with ${canResize ? 'size and position' : 'position only'}`, async t => {
        const page = (version, x) => {
            const data = groupedRevision(version, ['Release heading', 'Detail', 'Footer', 'Another slide']);
            const slide = data.deck.slides[0];
            slide.slideId = 256;
            Object.assign(slide.shapes[0], { x, y: 80, groupTransform: { canMove: true, canResize } });
            return data;
        };
        const editor = await openEditor(t, [page('v1', 100), page('v2', 105)], {
            confirm: () => assert.fail('Unexpected deletion prompt'),
        });
        const { byId, document, key, requests } = editor;
        const heading = byId('canvas').querySelector('.grouped.selectable');
        heading.focus();
        assert.match(heading.getAttribute('aria-keyshortcuts'), /Shift\+F10/);
        assert.equal(key(heading, 'F10', { shiftKey: true }), false);
        assertGroupedArrangeMenu(document, true);
        assert.equal(document.activeElement.getAttribute('aria-label'), 'Edit text');
        key(document.activeElement, 'Enter');
        const [text] = editor.fields();
        assert.equal(text.value, 'Release heading');
        assertSameNode(document.activeElement, text);
        assert.equal(byId('object-actions').disabled, false);
        byId('object-actions').click();
        assertGroupedArrangeMenu(document);
        slideMenuItems(document).get('Delete object').click();
        assert.ok(openSlideMenu(document));
        key(document.activeElement, 'Escape');
        text.focus();
        key(heading, 'Delete');
        assert.deepEqual(requests, [get]);

        const handle = byId('canvas').querySelector('[data-handle="move"]');
        assert.equal(rightClick(handle), false);
        key(document.activeElement, 'Escape');
        assertSameNode(document.activeElement, handle);
        assert.equal(rightClick(heading.querySelector('.shape-text')), false);
        assertGroupedArrangeMenu(document, true);
        key(document.activeElement, 'ArrowDown');
        key(document.activeElement, 'Enter');
        const dialog = byId('object-bounds-dialog');
        const fields = [...dialog.querySelectorAll('input:enabled')];
        assert.equal(dialog.open, true);
        assertSameNode(document.activeElement, fields[0]);
        assert.deepEqual(fields.map(field => field.name), canResize ? ['x', 'y', 'width', 'height'] : ['x', 'y']);
        assert.ok([...dialog.querySelectorAll('label[hidden] input')].every(field => field.disabled));
        fields[0].value = '105';
        dialog.querySelector('[value="apply"]').click();
        await setImmediate();
        assert.equal(dialog.open, false);
        assertSameNode(document.activeElement, byId('canvas').querySelector('.grouped.selectable'));
        assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { shape: 12, x: 105 })]);
    });
}

test('Slides validates and cancels object bounds drafts and undoes precise transforms', async t => {
    const initialWidth = 635013 / 12700;
    const changedWidth = 635014 / 12700;
    const page = (version, width) => {
        const data = identifiedRevision(version, [firstSlide]);
        const slide = data.deck.slides[0];
        Object.assign(slide.shapes[0], { x: 12701 / 12700, y: -12702 / 12700, width, height: 635017 / 12700 });
        slide.shapes[0].paragraphs.unshift({ text: 'Read-only', readOnly: true });
        slide.shapes.push({ ...shape([]), id: 2, drawing: { image: 0 } });
        return data;
    };
    const editor = await openEditor(t, [page('v1', initialWidth), proof(page('v2', changedWidth)), proof(page('v3', initialWidth))], {
        collaboration: true,
    });
    const { byId, document, requests } = editor;
    const [object, picture] = byId('canvas').querySelectorAll('.selectable');
    const dialog = byId('object-bounds-dialog');
    const width = dialog.querySelector('[name="width"]');
    const apply = dialog.querySelector('[value="apply"]');
    assert.deepEqual([...dialog.querySelectorAll('.dialog-actions button')].map(button => button.value), ['cancel', 'apply']);
    assertSameNode(dialog.querySelector('button[type="submit"]'), apply);

    const paragraph = object.querySelector('p');
    const range = document.createRange();
    range.selectNodeContents(paragraph);
    document.getSelection().addRange(range);
    assert.equal(rightClick(paragraph), true);
    assert.equal(openSlideMenu(document), undefined);
    document.getSelection().removeAllRanges();

    assert.equal(rightClick(picture), false);
    let items = slideMenuItems(document);
    assert.equal(items.has('Edit text'), false);
    for (const label of ['Size and position', 'Bring to front', 'Delete object']) assert.ok(items.has(label), label);
    items.get('Size and position').click();
    assert.equal(dialog.open, true);
    assert.equal(width.value, '50');
    dialog.querySelector('[value="cancel"]').click();

    function openBounds() {
        assert.equal(rightClick(object), false);
        items = slideMenuItems(document);
        assert.ok(items.has('Edit text'));
        items.get('Size and position').click();
        assert.equal(dialog.open, true);
    }
    function setWidth(value) {
        width.value = value;
        width.dispatchEvent(new document.defaultView.Event('input', { bubbles: true }));
    }
    openBounds();
    assert.deepEqual([...dialog.querySelectorAll('input')].map(field => field.valueAsNumber),
        [1.00008, -1.00016, 50.00102, 50.00134]);
    assert.equal(unloadBlocked(editor), false);
    apply.click();
    assert.equal(dialog.open, false);
    openBounds();
    setWidth('');
    assert.equal(width.validity.valueMissing, true);
    apply.click();
    assert.equal(dialog.open, true);
    setWidth('0');
    apply.click();
    assert.match(dialog.querySelector('.dialog-error').textContent, /positive width and height/);
    setWidth('10000000');
    apply.click();
    assert.match(dialog.querySelector('.dialog-error').textContent, /within the slide editor’s limits/);
    assert.equal(unloadBlocked(editor), true);
    dialog.querySelector('[value="cancel"]').click();
    assert.equal(dialog.open, false);
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(requests, [get]);

    openBounds();
    assert.equal(width.valueAsNumber, 50.00102);
    setWidth(String(changedWidth));
    apply.click();
    await setImmediate();
    assert.equal(dialog.open, false);
    assert.equal(byId('undo').disabled, false);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { shape: 1, width: changedWidth }),
        restore('v2')]);
});

test('Slides reorders by thumbnail drag and keyboard and replays the move by slide ID', async t => {
    const localFirst = [256, 'Local title'];
    const pictures = new Map([[256, 'data:image/png;base64,AQ=='], [257, 'data:image/png;base64,Ag==']]);
    const withPictures = (version, slides) => {
        const data = identifiedRevision(version, slides);
        data.deck.images = [];
        for (const slide of data.deck.slides) {
            const picture = pictures.get(slide.slideId);
            if (!picture) continue;
            const image = data.deck.images.push(picture) - 1;
            slide.shapes.push({ ...shape([]), id: 2, drawing: { image } });
        }
        return data;
    };
    const normal = version => withPictures(version, [localFirst, secondSlide, thirdSlide]);
    const moved = version => withPictures(version, [secondSlide, thirdSlide, localFirst]);
    const editor = await openEditor(t, [withPictures('v1'), normal('v2'), proof(moved('v3')), proof(normal('v4')), proof(moved('v5')),
        withPictures('v6', [secondSlide, localFirst, thirdSlide])], { collaboration: true, observeThumbnails: true });
    const rail = editor.byId('thumbnails');
    const dataTransfer = { setData() {} };
    const drag = (target, type) => {
        const event = new editor.document.defaultView.MouseEvent(type, { bubbles: true, cancelable: true, clientY: 299 });
        Object.defineProperty(event, 'dataTransfer', { value: dataTransfer });
        target.dispatchEvent(event);
    };
    editor.edit(0, localFirst[1]);
    const [first, second, last] = rail.children;
    editor.thumbnailObserver.show(first, true);
    editor.thumbnailObserver.show(second, true);
    const firstPicture = first.querySelector('img');
    const secondPicture = second.querySelector('img');
    const canvasPicture = editor.byId('canvas').querySelector('img');
    const [originalField] = editor.fields();
    last.getBoundingClientRect = () => ({ top: 200, height: 100 });
    drag(first, 'dragstart');
    drag(last, 'dragover');
    assert.equal(last.dataset.drop, 'after');
    drag(last, 'drop');
    await setImmediate();
    assert.equal(editor.byId('position').value, 'Slide 3 of 3');
    assertSameNodes(rail.children, [second, last, first]);
    assertSameNode(first.querySelector('img'), firstPicture);
    assertSameNode(second.querySelector('img'), secondPicture);
    assertSameNode(editor.byId('canvas').querySelector('img'), canvasPicture);
    assertSameNode(editor.fields()[0], originalField);
    assert.deepEqual(editor.values(), [localFirst[1]]);
    rail.firstElementChild.click();
    editor.byId('undo').click();
    await setImmediate();
    assert.equal(editor.byId('position').value, 'Slide 1 of 3');
    assertSameNodes(rail.children, [first, second, last]);
    assertSameNode(first.querySelector('img'), firstPicture);
    assertSameNode(second.querySelector('img'), secondPicture);
    assert.deepEqual(editor.values(), [localFirst[1]]);
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), [firstSlide[1]]);
    assert.equal(editor.thumbnail(0), firstSlide[1]);
    editor.byId('redo').click();
    const [field] = editor.fields();
    field.click();
    const frame = editor.byId('canvas').querySelector('.object-frame');
    assert.ok(frame);
    field.setSelectionRange(1, 4, 'backward');
    editor.key(field, 'y', { ctrlKey: true });
    await setImmediate();
    assertSameNodes(rail.children, [second, last, first]);
    assertSameNode(first.querySelector('img'), firstPicture);
    assertSameNode(editor.fields()[0], field);
    assertSameNode(editor.byId('canvas').querySelector('.object-frame'), frame);
    assertSameNode(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd, field.selectionDirection], [1, 4, 'backward']);
    rail.lastElementChild.focus();
    editor.key(rail.lastElementChild, 'ArrowUp', { shiftKey: true });
    await setImmediate();
    assert.equal(editor.byId('position').value, 'Slide 2 of 3');
    assertSameNode(rail.children[1], first);
    assertSameNode(editor.document.activeElement, first);
    assertSameNode(editor.fields()[0], field);
    editor.thumbnailObserver.show(second, false);
    editor.thumbnailObserver.show(second, true);
    assert.equal(second.querySelector('img').src, pictures.get(secondSlide[0]));
    editor.edit(0, 'Edited after reorder');
    assert.equal(editor.thumbnail(1), 'Edited after reorder');
    editor.byId('undo').click();
    assert.equal(editor.thumbnail(1), localFirst[1]);
    assert.deepEqual(editor.requests, [get, post('v1', change(0, localFirst[1])),
        postEdit('v2', 'slideMove', 0, { target: 2 }), restore('v3'), restore('v4'), chained(postEdit('v5', 'slideMove', 2, { target: 1 }))]);
});

test('Slides restores deleted tables without a prompt and retains earlier text history', async t => {
    const initial = identifiedRevision('v1');
    const table = { ...shape([]), id: 8, table: { canEdit: true, columns: [22, 38], rows: [
        { height: 10, cells: [{ column: 0, rowSpan: 1, colSpan: 1, text: 'Row 1' }] },
        { height: 10, cells: [{ column: 0, rowSpan: 1, colSpan: 1, text: 'Row 2' }] },
    ] } };
    initial.deck.slides[0].shapes.push(table);
    const saved = identifiedRevision('v2', [[256, 'Local title'], secondSlide, thirdSlide]);
    saved.deck.slides[0].shapes.push(table);
    const deleted = identifiedRevision('v3', [[256, 'Local title'], secondSlide, thirdSlide]);
    const editor = await openEditor(t, [initial, saved, proof(deleted), proof({ ...saved, version: 'v4' })], {
        collaboration: true, confirm: () => assert.fail('Unexpected deletion prompt'),
    });
    editor.edit(0, 'Local title');
    editor.document.querySelector('#canvas td').click();
    editor.menuAction('object-actions', 'Delete table');
    await setImmediate();
    assertNoNode(editor.document.querySelector('#canvas td'));
    editor.key(editor.document.body, 'z', { ctrlKey: true });
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'tableDelete', 0, { shape: 8 }), restore('v3')]);
    assert.equal(editor.document.querySelector('#canvas td').textContent, 'Row 1');
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
});

test('Slides moves and resizes an unambiguous table without first separating the objects', async t => {
    function imported(version, x = 0, width = 22) {
        const data = sizedTable(version, width);
        const slide = data.deck.slides[0];
        slide.slideId = 256;
        slide.shapes[1].x = x;
        Object.assign(slide.shapes[1].table, { textOnly: true, canSeparateObjects: true });
        return data;
    }
    const { byId, requests, key, openTableTools, document } = await openEditor(t,
        [imported('v1'), proof(imported('v2', 1)), proof(imported('v3', 1, 32))]);
    const canvas = byId('canvas');
    canvas.querySelector('td').click();
    const move = canvas.querySelector('[data-handle="move"]');
    move.focus();
    key(move, 'ArrowRight');
    await setImmediate();
    assert.ok(canvas.querySelector('[data-table-axis="column"]'));
    openTableTools();
    const width = byId('table-width');
    assert.ok(!width.disabled && byId('table-text-only').hidden);
    width.value = '32';
    width.dispatchEvent(new document.defaultView.Event('change'));
    await setImmediate();
    const table = { shape: 8, type: 'table', slideId: 256 };
    assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { ...table, x: 1 }),
        chained(postEdit('v2', 'tableColumnWidth', 0, { ...table, column: 0, width: 32 }))]);
});

test('Slides separates an eligible table and shape only on request, and Undo restores the shared ID', async t => {
    function imported(version, locked) {
        const data = sizedTable(version);
        const slide = data.deck.slides[0];
        slide.slideId = 256;
        if (locked) Object.assign(slide.shapes[1].table, { textOnly: true, canSeparateObjects: true });
        else slide.shapes.push({ ...shape(['Footer']), id: 9 });
        return data;
    }
    const { byId, requests, openTableTools } = await openEditor(t,
        [imported('v1', true), proof(imported('v2', false)), proof(imported('v3', true))]);
    const selectTable = () => byId('canvas').querySelector('td').click();
    selectTable();
    openTableTools();
    const action = byId('separate-table-objects');
    assert.ok(!action.hidden && !action.disabled);
    action.click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'separateTableObjects', 0, { slideId: 256, shape: 8 })]);
    selectTable();
    assert.ok(action.hidden);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v2'));
    selectTable();
    assert.equal(action.hidden, false);
});

test('Slides allows cell text selection and editing with locked layout when a table shares an object ID', async t => {
    const data = revision('v1');
    const textTable = {
        ...shape([]), id: 8, table: { canEdit: true, textOnly: true, columns: [22, 38], rows: [
            { height: 18, cells: [
                { column: 0, rowSpan: 1, colSpan: 1, text: 'First' },
                { column: 1, rowSpan: 1, colSpan: 1, text: 'Before' },
            ] },
        ] },
    };
    data.deck.slides[0].shapes.push(textTable);
    const saved = structuredClone(data);
    saved.version = 'v2';
    saved.csrfToken = 'token-v2';
    saved.deck.slides[0].shapes[1].table.rows[0].cells[1].text = 'After';
    const editor = await openEditor(t, [data, saved], { confirm: () => assert.fail('Unexpected deletion prompt') });
    const { byId, document, key, requests } = editor;
    const { MouseEvent, PointerEvent } = document.defaultView;
    const canvas = byId('canvas');
    const box = canvas.querySelector('.text-only-table');
    assertNoNode(box.querySelector('[data-table-axis]'));
    const [first, second] = box.querySelectorAll('td');
    canvas.getBoundingClientRect = () => ({ width: 100, height: 100 });
    box.focus();
    assert.equal(byId('table-tools-button').disabled, false);
    assert.equal(editor.openTableTools(), true);
    assert.equal(byId('table-tools').hidden, false);
    assert.match(byId('table-text-only').textContent, /shares an object ID/);
    assert.ok(byId('separate-table-objects').hidden);
    assert.equal(byId('table-text-only').hidden, false);
    assert.equal(byId('object-actions').disabled, true);
    assert.equal(canvas.querySelectorAll('.object-handle').length, 0);
    assert.ok([...byId('table-tools').querySelectorAll('[data-table-layout]')].every(control => control.hidden));
    assert.ok([...byId('table-tools').querySelectorAll('[data-table-command]')].every(button => button.disabled));
    assert.equal(editor.tableCommand('rowAfter'), false);
    assert.equal(editor.menuAction('object-actions', 'Delete table'), false);
    for (const [id, value] of [
        ['table-width', '60'], ['table-height', '20'], ['table-fill', '#123456'], ['table-border', '#abcdef'],
    ]) {
        assert.equal(byId(id).disabled, true);
        editor.controlValue(id, value);
    }
    key(box, 'Delete');
    key(box, 'ArrowRight');
    const pointer = (type, x) => box.dispatchEvent(new PointerEvent(type, {
        bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: x, clientY: 10,
    }));
    assert.equal(pointer('pointerdown', 10), true);
    pointer('pointermove', 30);
    pointer('pointerup', 30);
    assert.deepEqual(requests, [get]);

    second.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    assertSameNode(document.activeElement, byId('cell-text'));
    assert.equal(byId('cell-text').value, 'Before');
    key(byId('cell-text'), 'Escape');
    first.click();
    editor.openTableTools();
    byId('table-edit-cell').click();
    assert.equal(byId('cell-text').value, 'First');
    key(byId('cell-text'), 'Escape');
    box.focus();
    key(box, 'Enter');
    assertSameNode(document.activeElement, first);
    key(first, 'ArrowRight', { shiftKey: true });
    assertSameNode(document.activeElement, second);
    assert.equal(byId('table-position').textContent, 'Rows 1 to 1, columns 1 to 2');
    key(second, 'Enter');
    assertSameNode(document.activeElement, byId('cell-text'));
    editor.input('cell-text', 'After');
    key(byId('cell-text'), 'Enter');
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 1, text: 'After' })]);
    assertNoNode(byId('cell-text'));
    const savedCell = canvas.querySelector('.text-only-table [data-cell-selected]');
    assert.equal(savedCell.textContent, 'After');
    assertSameNode(document.activeElement, savedCell);
});

test('Slides renders spanned native table cells and posts logical cell and axis addresses', async t => {
    const data = revision('v1');
    const cell = (column, text, extra) => ({ column, rowSpan: 1, colSpan: 1, text,
        fill: '#123456', border: '#AABBCC', ...extra });
    data.deck.slides[0].shapes.push({
        ...shape([]), id: 8, table: { canEdit: true, columns: [22, 38], rows: [
            { height: 10, cells: [cell(0, 'Merged', { rowSpan: 2 }), cell(1, 'Upper')] },
            { height: 18, cells: [cell(1, 'Lower')] },
        ] },
    });
    const resized = structuredClone(data);
    resized.version = 'v3';
    resized.csrfToken = 'token-v3';
    resized.deck.slides[0].shapes[1].table.rows[1].height = 25;
    const editor = await openEditor(t, [data, { ...data, version: 'v2', csrfToken: 'token-v2' }, resized]);
    const canvas = editor.byId('canvas');
    const cells = canvas.querySelectorAll('td');
    assert.equal(cells.length, 3);
    assert.equal(cells[0].rowSpan, 2);
    assertNoNode(canvas.querySelector('[data-table-axis]'));
    assert.equal(cells[0].style.backgroundColor, 'rgb(18, 52, 86)');
    assert.equal(cells[2].dataset.column, '1');
    cells[0].click();
    assert.equal(canvas.querySelectorAll('.object-handle').length, 1);
    assert.equal(editor.tableCommand('fitRow'), false);
    assert.equal(editor.tableCommand('rowAfter'), true);
    assert.equal(openSlideMenu(editor.document), undefined);
    await setImmediate();
    canvas.querySelector('td[data-row="1"]').click();
    editor.openTableTools();
    editor.controlValue('table-height', '25');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableInsertRow', 0, { shape: 8, row: 2 }),
        postEdit('v2', 'tableRowHeight', 0, { shape: 8, row: 1, height: 25 })]);
    assert.equal(editor.byId('table-position').textContent, 'Row 2, column 2');
});

function editedCellRevision(version, text) {
    const data = tableDraftRevision(version);
    data.deck.slides[0].shapes[1].table.rows[0].cells[0].text = text;
    return proof(data);
}

test('Slides keeps the double-clicked word selected across formatted cell runs', async t => {
    const data = tableDraftRevision('v1');
    const cell = data.deck.slides[0].shapes[1].table.rows[0].cells[0];
    cell.text = '📊 Total sales';
    cell.textRuns = [{ start: 3, length: 5, bold: true }];
    const { byId, document, key, requests } = await openEditor(t, [data]);
    const td = byId('canvas').querySelector('td');
    const span = td.querySelector('span');
    const range = document.createRange();
    range.selectNodeContents(span);
    document.getSelection().addRange(range);
    span.dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    const field = byId('cell-text');
    assert.equal(field.value.slice(field.selectionStart, field.selectionEnd), 'Total');
    key(field, 'Escape');
    assertSameNode(td.querySelector('span'), span);
    assert.equal(td.firstElementChild.hidden, false);
    assert.deepEqual(requests, [get]);
});

test('Slides edits table text inline, leaves composition and Shift+Enter native and restores the cell on undo', async t => {
    const text = '📊\n合計';
    const editor = await openEditor(t, [tableDraftRevision('v1'), editedCellRevision('v2', text),
        editedCellRevision('v3', 'First'), editedCellRevision('v4', text)]);
    const { byId, key, document, requests } = editor;
    const canvas = byId('canvas');
    const stage = canvas.parentElement;
    const cell = () => canvas.querySelector('td');
    cell().click();
    stage.scrollLeft = 59;
    stage.scrollTop = 42;
    assert.equal(key(cell(), 'F2'), false);
    const field = byId('cell-text');
    assertSameNode(document.activeElement, field);
    assert.equal(field.maxLength, 32767);
    assert.equal(field.style.fontSize, cell().firstElementChild.style.fontSize);
    assert.equal(field.selectionStart, 5);
    assert.equal(cell().firstElementChild.hidden, true);
    assert.equal(canvas.querySelectorAll('.object-handle').length, 1);
    field.click();
    assertSameNode(document.activeElement, field);
    assert.equal(key(field, 'Enter', { shiftKey: true }), true);
    field.dispatchEvent(new document.defaultView.CompositionEvent('compositionstart', { bubbles: true }));
    editor.input('cell-text', text);
    assert.equal(unloadBlocked(editor), true);
    assert.equal(key(field, 'Enter'), true);
    assert.equal(key(field, 'Escape', { isComposing: true }), true);
    field.dispatchEvent(new document.defaultView.CompositionEvent('compositionend', { bubbles: true }));
    assert.equal(key(field, 'z', { ctrlKey: true }), true);
    assert.deepEqual(requests, [get]);
    assert.equal(key(field, 'Enter'), false);
    await setImmediate();
    assertNoNode(byId('cell-text'));
    assert.equal(unloadBlocked(editor), false);
    assert.equal(cell().textContent, text);
    assertSameNode(document.activeElement, cell());
    assert.match(editor.thumbnail(0), /合計/);
    assert.deepEqual([stage.scrollLeft, stage.scrollTop], [59, 42]);
    key(cell(), 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(cell().textContent, 'First');
    assertSameNode(document.activeElement, cell());
    byId('redo').click();
    await setImmediate();
    assert.equal(cell().textContent, text);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text }),
        restore('v2'), restore('v3')]);
});

test('Slides replaces cell text by typing and commits the original cell while selection changes', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [tableDraftRevision('v1'), () => pending.promise]);
    const { byId, key, document, requests } = editor;
    const canvas = byId('canvas');
    const [first, second] = canvas.querySelectorAll('td');
    first.click();
    assert.equal(key(first, 'x', { ctrlKey: true }), true);
    assert.equal(key(first, 'x', { isComposing: true }), true);
    assertNoNode(byId('cell-text'));
    assert.equal(key(first, '📊'), false);
    const field = byId('cell-text');
    assert.equal(field.value, '📊');
    assert.equal(field.selectionStart, 2);
    assert.equal(byId('save').disabled, false);
    assert.equal(unloadBlocked(editor), true);
    second.click();
    await setImmediate();
    assert.equal(field.readOnly, true);
    assertSameNode(document.activeElement, second);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text: '📊' })]);
    pending.resolve(Response.json(editedCellRevision('v2', '📊')));
    await setImmediate();
    assert.equal(canvas.querySelector('td').textContent, '📊');
    assertSameNode(document.activeElement, canvas.querySelector('td[data-column="1"]'));
    assert.equal(byId('table-position').textContent, 'Row 1, column 2');
    assertNoNode(byId('cell-text'));
    assert.equal(unloadBlocked(editor), false);
    first.dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    assertNoNode(byId('cell-text'));
});

test('Slides waits for composition to finish on cell blur and saves the original slide during navigation', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [tableDraftRevision('v1'), () => pending.promise]);
    const { byId, key, document, requests } = editor;
    const first = byId('canvas').querySelector('td');
    first.click();
    key(first, 'Enter');
    const field = byId('cell-text');
    const { CompositionEvent } = document.defaultView;
    field.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
    editor.input('cell-text', 'Pending');
    byId('next').focus();
    await setImmediate();
    assert.deepEqual(requests, [get]);
    field.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }));
    editor.input('cell-text', '確定');
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text: '確定' })]);
    byId('next').click();
    assert.equal(byId('position').value, 'Slide 2 of 2');
    pending.resolve(Response.json(editedCellRevision('v2', '確定')));
    await setImmediate();
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.equal(unloadBlocked(editor), false);
    byId('previous').click();
    assert.equal(byId('canvas').querySelector('td').textContent, '確定');
    assertNoNode(byId('cell-text'));
});

test('Slides holds a peer update while editing a cell and never sends the stale command', async t => {
    const peer = text => ({ ...tableDraftRevision(text), presenceScope: 'presence-deck' });
    const editor = await openEditor(t, [peer('v1'), peer('v2')], { collaboration: true });
    const { byId, key, requests } = editor;
    const first = byId('canvas').querySelector('td');
    first.click();
    key(first, 'Enter');
    editor.input('cell-text', 'Keep this');
    await editor.advance(5000, 'v2');
    key(byId('cell-text'), 'Enter');
    await setImmediate();
    assert.deepEqual(requests, [get]);
    assert.equal(byId('cell-text').value, 'Keep this');
    assert.match(byId('message').textContent, /presentation changed/i);
    key(byId('cell-text'), 'Escape');
    await editor.advance(5000);
    assert.deepEqual(requests, [get, get]);
    assert.equal(editor.snapshot().version, 'v2');
});

test('Slides retains the cell draft when a save response has different text', async t => {
    const editor = await openEditor(t, [tableDraftRevision('v1'), editedCellRevision('v2', 'Other')]);
    const { byId, key, requests } = editor;
    const cell = byId('canvas').querySelector('td');
    cell.click();
    key(cell, 'x');
    key(byId('cell-text'), 'Enter');
    await setImmediate();
    assert.equal(byId('cell-text').value, 'x');
    assert.equal(byId('cell-text').readOnly, true);
    assert.match(byId('message').textContent, /saved table cell did not match/i);
    assert.equal(unloadBlocked(editor), true);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text: 'x' })]);
});

test('Slides tabs across merged anchors in both directions and keeps editing after a save', async t => {
    function merged(version, text) {
        const data = sizedTable(version);
        const rows = data.deck.slides[0].shapes[1].table.rows;
        rows[0].cells[0].rowSpan = 2;
        rows[0].cells[1].text = text;
        rows[1].cells.shift();
        return data;
    }
    const editor = await openEditor(t, [merged('v1', 'Second'), proof(merged('v2', 'Saved'))]);
    const { byId, key, document, requests } = editor;
    const cells = () => byId('canvas').querySelectorAll('td');
    cells()[0].click();
    assert.equal(key(cells()[0], 'Tab', { shiftKey: true }), true);
    key(cells()[0], 'Tab');
    assertSameNode(document.activeElement, cells()[1]);
    key(cells()[1], 'Enter');
    editor.input('cell-text', 'Saved');
    key(byId('cell-text'), 'Tab');
    await setImmediate();
    assertSameNode(byId('cell-text').parentElement, cells()[2]);
    assert.equal(byId('cell-text').value, 'Last');
    assert.equal(byId('cell-text').selectionStart, 0);
    assert.equal(byId('cell-text').selectionEnd, 4);
    assert.equal(key(byId('cell-text'), 'Tab'), true);
    key(byId('cell-text'), 'Tab', { shiftKey: true });
    assertSameNode(byId('cell-text').parentElement, cells()[1]);
    key(byId('cell-text'), 'Tab', { shiftKey: true });
    assertSameNode(byId('cell-text').parentElement, cells()[0]);
    key(byId('cell-text'), 'Escape');
    assertSameNode(document.activeElement, cells()[0]);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 1, text: 'Saved' })]);
});

test('Slides keeps a failed cell save available for correction and explicit retry', async t => {
    const editor = await openEditor(t, [tableDraftRevision('v1'),
        Response.json({ error: 'Rejected' }, { status: 422 }), editedCellRevision('v2', 'Corrected')]);
    const { byId, key, requests } = editor;
    const first = byId('canvas').querySelector('td');
    first.click();
    key(first, 'Enter');
    const field = byId('cell-text');
    editor.input('cell-text', 'Rejected');
    key(field, 's', { ctrlKey: true });
    await setImmediate();
    assert.equal(field.readOnly, false);
    assert.equal(unloadBlocked(editor), true);
    field.blur();
    await setImmediate();
    assert.equal(requests.length, 2);
    field.focus();
    editor.input('cell-text', 'Corrected');
    byId('save').click();
    await setImmediate();
    assertNoNode(byId('cell-text'));
    assert.equal(unloadBlocked(editor), false);
    assert.equal(byId('canvas').querySelector('td').textContent, 'Corrected');
    assert.deepEqual(requests, [get, ...['Rejected', 'Corrected'].map(text =>
        postEdit('v1', 'tableText', 0, { shape: 8, row: 0, column: 0, text }))]);
});

test('Slides formats selected table cells after saving text and retains selection through Undo and Redo', async t => {
    const texts = ['Local title', 'Detail', 'Footer', 'Another slide'];
    const table = (version, bold) => {
        const data = tableDraftRevision(version, texts);
        const table = data.deck.slides[0].shapes[1].table;
        table.textOnly = true;
        for (const cell of table.rows[0].cells) cell.format = { bold };
        return data;
    };
    const initial = table('v1', false);
    initial.deck.slides[0].shapes[0].paragraphs[0].text = 'Title';
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [initial, () => pending.promise, proof(table('v3', true)),
        proof(table('v4', false)), proof(table('v5', true)), proof(table('v6', false))]);
    const { byId, document, key, requests } = editor;
    editor.edit(0, texts[0]);
    const canvas = byId('canvas');
    const [first, second] = canvas.querySelectorAll('td');
    second.click();
    key(second, 'ArrowLeft', { shiftKey: true });
    assert.ok(slideCommands(document).suggested.includes('bold'));
    assert.equal(byId('bullets').disabled, true);
    assert.equal(byId('table-fill').disabled, true);
    assert.equal(key(first, 'b', { ctrlKey: true }), false);
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', change(0, texts[0]))]);
    assert.equal(byId('bold').disabled, true);
    pending.resolve(Response.json(table('v2', false)));
    await setImmediate();
    assert.deepEqual(requests.at(-1), postEdit('v2', 'tableTextFormat', 0,
        { shape: 8, row: 0, column: 0, rows: 1, columns: 2, tableFormat: { bold: true } }));
    for (const [command, pressed] of [[null, true], ['undo', false], ['redo', true], ['undo', false]]) {
        if (command) byId(command).click();
        await setImmediate();
        assert.equal(byId('bold').getAttribute('aria-pressed'), String(pressed));
        assertSameNode(document.activeElement, canvas.querySelector('td'));
        assert.equal(canvas.querySelectorAll('[data-cell-selected]').length, 2);
        assert.equal(editor.values()[0], texts[0]);
    }
    assert.deepEqual(requests.slice(3), [restore('v3'), restore('v4'), restore('v5')]);
    byId('undo').click();
    assert.equal(editor.values()[0], 'Title');
    assert.equal(byId('bullets').disabled, false);
});

test('Slides applies each text control to the active cell and returns keyboard focus there', async t => {
    const changes = [{ bold: false }, { italic: true }, { underline: true }, { strike: true },
        { fontFamily: 'Arial' }, { fontSize: 18.25 }, { color: '#ABCDEF' }, { align: 'right' }];
    const initial = { bold: true, fontFamily: 'Imported font', fontSize: 11, color: '#203040', align: 'center' };
    const revisions = Array.from({ length: changes.length + 1 }, (_, index) => {
        const data = tableDraftRevision('v' + (index + 1));
        const cell = data.deck.slides[0].shapes[1].table.rows[0].cells[1];
        cell.format = Object.assign({}, initial, ...changes.slice(0, index));
        cell.textRuns = [{ start: 0, length: cell.text.length, bold: cell.format.bold, color: cell.format.color }];
        return data;
    });
    const editor = await openEditor(t, revisions);
    const { byId, key, document, requests } = editor;
    const cell = () => byId('canvas').querySelector('[data-column="1"]');
    cell().click();
    assert.equal(byId('bold').getAttribute('aria-pressed'), 'true');
    assert.equal(byId('font-family').value, initial.fontFamily);
    assert.equal(byId('text-color').value, initial.color);
    assert.equal(document.querySelector('[data-align="center"]').getAttribute('aria-pressed'), 'true');
    const size = byId('font-size');
    size.focus();
    editor.input('font-size', '20');
    key(size, 'Escape');
    assert.equal(size.value, '11');
    assertSameNode(document.activeElement, cell());
    const actions = [
        () => byId('bold').click(),
        () => key(cell(), 'i', { metaKey: true }),
        () => key(cell(), 'u', { ctrlKey: true }),
        () => byId('strike').click(),
        () => editor.controlValue('font-family', 'Arial'),
        () => { size.focus(); editor.input('font-size', '18.25'); key(size, 'Enter'); },
        () => editor.controlValue('text-color', '#abcdef'),
        () => document.querySelector('[data-align="right"]').click(),
    ];
    for (const [i, action] of actions.entries()) {
        action();
        await setImmediate();
        assert.deepEqual(requests[i + 1], postEdit('v' + (i + 1), 'tableTextFormat', 0,
            { shape: 8, row: 0, column: 1, tableFormat: changes[i] }));
        assertSameNode(document.activeElement, cell());
        assertNoNode(byId('cell-text'));
    }
    assert.equal(unloadBlocked(editor), false);
    assert.equal(requests.length, actions.length + 1);
    for (const root of [byId('canvas'), byId('thumbnails')]) {
        const text = root.querySelectorAll('td')[1].firstChild;
        assert.equal(text.style.textAlign, 'right');
        assert.equal(text.style.fontSize, '18.25cqw');
        assert.equal(text.style.fontStyle, 'italic');
        assert.match(text.style.fontFamily, /Arial/);
        assert.equal(text.firstChild.style.textDecoration, 'underline line-through');
        assert.equal(text.firstChild.style.color, 'rgb(171, 205, 239)');
    }
    key(cell(), 'Escape');
    assert.equal(byId('bold').disabled, true);
});

test('Slides blocks unsafe table formatting and protects unsaved cell text', async t => {
    const data = tableDraftRevision('v1');
    data.deck.slides[0].shapes[1].table.rows[0].cells[0].formatReadOnly = true;
    const editor = await openEditor(t, [data]);
    const { byId, key, document, requests } = editor;
    const [first, second] = byId('canvas').querySelectorAll('td');
    first.click();
    assert.equal(byId('bold').disabled, true);
    assert.match(slideCommands(document).reason(byId('bold')), /read-only/);
    key(first, 'ArrowRight', { shiftKey: true });
    assert.equal(byId('font-family').disabled, true);
    assert.equal(key(second, 'i', { metaKey: true }), true);
    second.click();
    assert.equal(byId('bold').disabled, false);
    key(second, 'Enter');
    editor.input('cell-text', 'Unsent text');
    byId('bold').click();
    assertSameNode(byId('cell-text').parentElement, second);
    assert.equal(byId('cell-text').value, 'Unsent text');
    assertSameNode(document.activeElement, byId('cell-text'));
    assert.deepEqual(requests, [get]);
});

test('Slides drags only interior table separators at canvas zoom and cancels without saving', async t => {
    const editor = await openEditor(t, [sizedTable('v1'), sizedTable('v2', 30), sizedTable('v3', 30, 1)]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const { PointerEvent } = editor.document.defaultView;
    const pointer = (line, type, clientX = 0, clientY = 0) => line.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true,
    }));
    assert.equal(canvas.querySelectorAll('[data-table-axis]').length, 2);
    assertNoNode(editor.byId('thumbnails').querySelector('[data-table-axis]'));
    const column = canvas.querySelector('[data-table-axis="column"]');
    canvas.querySelector('td[data-column="1"][data-row="1"]').click();
    for (const cancel of ['Escape', 'pointercancel', 'lostpointercapture']) {
        pointer(column, 'pointerdown');
        pointer(column, 'pointermove', 16);
        assert.equal(column.style.transform, 'translateX(16px)');
        if (cancel === 'Escape') editor.key(editor.document.activeElement, cancel);
        else pointer(column, cancel);
        assert.equal(column.style.transform, '');
        pointer(column, 'pointerup', 16);
    }
    pointer(column, 'pointerdown');
    pointer(column, 'pointerup', 2, 12);
    assert.deepEqual(editor.requests, [get]);
    pointer(column, 'pointerdown');
    pointer(column, 'pointerup', 16, 5);
    await setImmediate();
    assert.equal(editor.byId('table-position').textContent, 'Row 2, column 2');
    const row = canvas.querySelector('[data-table-axis="row"]');
    pointer(row, 'pointerdown');
    pointer(row, 'pointerup', 10, -70);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 8, column: 0, width: 30 }),
        postEdit('v2', 'tableRowHeight', 0, { shape: 8, row: 0, height: 1 })]);
});

test('Slides AutoFits rendered table content across the whole axis, saves once and supports undo', async t => {
    const editor = await openEditor(t, [sizedTable('v1'), proof(sizedTable('v2', 33)), proof(sizedTable('v3')),
        proof(sizedTable('v4', 22, 16))]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const { MouseEvent } = editor.document.defaultView;
    function fit(axis, dimension, extents) {
        const cells = canvas.querySelectorAll(`td[data-${axis}="0"] > div`);
        cells.forEach((text, i) => {
            text.parentElement.style.border = '1px solid';
            text.getBoundingClientRect = () => ({ [dimension]: text.style[dimension] === 'max-content' ? extents[i] : 0 });
        });
        canvas.querySelector(`[data-table-axis="${axis}"]`).dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
        assert.ok([...cells].every(text => !text.style[dimension]));
        assertNoNode(editor.byId('cell-text'));
    }
    fit('column', 'width', [17, 63.5]);
    await setImmediate();
    editor.byId('undo').click();
    await setImmediate();
    fit('row', 'height', [12, 30]);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 8, column: 0, width: 33 }),
        restore('v2'), chained(postEdit('v3', 'tableRowHeight', 0, { shape: 8, row: 0, height: 16 }))]);
    canvas.querySelector('td').dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
    assertSameNode(editor.byId('cell-text').parentElement, canvas.querySelector('td'));
});

test('Slides retains the original and proposed table sizes after an AutoFit conflict', async t => {
    const editor = await openEditor(t, [sizedTable('v1'), conflict()]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 100, height: 100 });
    canvas.querySelector('td > div').getBoundingClientRect = () => ({ width: 36 });
    const fit = () => canvas.querySelector('[data-table-axis="column"]').dispatchEvent(
        new editor.document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    fit();
    await setImmediate();
    fit();
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local, original] = editor.byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /column 1\nwidth: 36/);
    assert.match(original.value, /Width: 22 pt/);
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 8, column: 0, width: 36 })]);
});

test('Slides keeps AutoFit available for the last column and hides separators on transformed tables', async t => {
    const data = sizedTable('v1');
    const shapes = data.deck.slides[0].shapes;
    for (const extra of [{ groupPath: [7], groupMatrix: { a: 2, b: 0, c: 0, d: 2 } },
        { drawing: { rotation: 45 } }, { drawing: { flipVertical: true } }]) {
        shapes.push({ ...shapes[1], id: 8 + shapes.length, ...extra });
    }
    const saved = structuredClone(data);
    saved.version = 'v2';
    saved.deck.slides[0].shapes[1].table.columns[1] = 45;
    const editor = await openEditor(t, [data, saved]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 100, height: 100 });
    assert.equal(canvas.querySelectorAll('[data-table-axis]').length, 2);
    canvas.querySelector('td[data-column="1"]').click();
    canvas.querySelector('td[data-column="1"] > div').getBoundingClientRect = () => ({ width: 45 });
    assert.equal(editor.tableCommand('fitColumn'), true);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 8, column: 1, width: 45 })]);
});

test('Slides enables direct merge and split for the selected cells and keeps the table panel open', async t => {
    const merged = tableDraftRevision('v2');
    const cells = merged.deck.slides[0].shapes[1].table.rows[0].cells;
    cells[0].colSpan = 2;
    cells.pop();
    const editor = await openEditor(t, [tableDraftRevision('v1'), merged, tableDraftRevision('v3')]);
    const { byId, document, key, requests } = editor;
    const canvas = byId('canvas');
    const first = canvas.querySelector('td');
    first.click();
    assert.equal(editor.tableCommand('tableMerge'), false);
    assert.equal(editor.tableCommand('tableDeleteRow'), false);
    rightClick(first);
    const menu = slideMenuItems(document);
    assert.equal(isMenuItemDisabled(menu.get('Merge selected cells')), true);
    assert.match(menu.get('Delete row').title, /at least one row/);
    key(document.activeElement, 'Escape');

    key(first, 'ArrowRight', { shiftKey: true });
    assert.equal(editor.tableCommand('tableMerge'), true);
    await setImmediate();
    assert.equal(byId('table-tools').hidden, false);
    assert.equal(canvas.querySelector('td[data-cell-selected]').colSpan, 2);
    assert.equal(editor.tableCommand('tableMerge'), false);
    assert.equal(editor.tableCommand('tableSplit'), true);
    await setImmediate();
    assert.equal(editor.tableCommand('tableSplit'), false);
    assert.equal(openSlideMenu(document), undefined);
    assert.deepEqual(requests, [get,
        postEdit('v1', 'tableMerge', 0, { shape: 8, row: 0, column: 0, rows: 1, columns: 2 }),
        postEdit('v2', 'tableSplit', 0, { shape: 8, row: 0, column: 0 }),
    ]);
});

test('Slides drafts preserve a focused table width through autosave and commit it to the selected cell', async t => {
    const pending = Promise.withResolvers();
    const texts = ['Autosaved title', 'Detail', 'Footer', 'Another slide'];
    const saved = tableDraftRevision('v3', texts);
    saved.deck.slides[0].shapes[1].table.columns[1] = 45;
    const editor = await openEditor(t, [tableDraftRevision('v1'), () => pending.promise, saved], { collaboration: true });
    const { byId, document, key, requests } = editor;
    editor.edit(0, texts[0]);
    await editor.advance(1500);
    assert.deepEqual(requests, [get, post('v1', change(0, texts[0]))]);

    byId('canvas').querySelectorAll('td')[1].click();
    const width = byId('table-width');
    width.focus();
    editor.input('table-width', '45');
    pending.resolve(Response.json(tableDraftRevision('v2', texts)));
    await setImmediate();
    assertSameNode(document.activeElement, width);
    assert.equal(width.value, '45');
    assert.equal(unloadBlocked(editor), true);
    assert.equal(byId('save-status').textContent, 'Draft');
    editor.controlValue('table-width', width.value);
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', change(0, texts[0])),
        postEdit('v2', 'tableColumnWidth', 0, { shape: 8, column: 1, width: 45 })]);
    assert.equal(unloadBlocked(editor), false);
    assert.equal(byId('save-status').textContent, 'Saved');

    const height = byId('table-height');
    height.focus();
    editor.input('table-height', '20');
    key(height, 'Escape');
    assert.equal(height.value, '10');
    assert.equal(unloadBlocked(editor), false);
    editor.input('table-height', '25');
    byId('canvas').querySelector('td').click();
    assert.equal(height.value, '10');
    assert.equal(width.value, '22');
    assert.equal(unloadBlocked(editor), false);
    editor.controlValue('table-height', height.value);
    assert.equal(requests.length, 3);
});

test('Slides drafts delay a peer refresh until the row height draft is discarded', async t => {
    const pending = Promise.withResolvers();
    const initial = { ...tableDraftRevision('v1'), presenceScope: 'presence-deck' };
    const remote = { ...tableDraftRevision('v2'), presenceScope: 'presence-deck' };
    remote.deck.slides[0].shapes[1].table.rows[0].height = 30;
    const editor = await openEditor(t, [initial, () => pending.promise, remote], { collaboration: true });
    const { byId, document, key, requests } = editor;
    byId('canvas').querySelector('td').click();
    await editor.advance(5000, 'v2');
    assert.deepEqual(requests, [get, get]);
    const height = byId('table-height');
    height.focus();
    editor.input('table-height', '25');
    pending.resolve(Response.json(remote));
    await setImmediate();
    assert.equal(editor.snapshot().version, 'v1');
    assertSameNode(document.activeElement, height);
    assert.equal(height.value, '25');
    assert.equal(unloadBlocked(editor), true);

    key(height, 'Escape');
    assert.equal(unloadBlocked(editor), false);
    await editor.advance(5000);
    assert.equal(editor.snapshot().version, 'v2');
    assert.equal(height.value, '30');
    assert.deepEqual(requests, [get, get, get]);
});

test('Slides drafts warn for modified cell and authoring forms and keep a conflicted cell selectable', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [tableDraftRevision('v1'), () => pending.promise]);
    const { byId, document, requests } = editor;
    editor.fields()[0].focus();
    byId('font-size').focus();
    editor.input('font-size', '20');
    assert.equal(unloadBlocked(editor), true);
    editor.key(byId('font-size'), 'Escape');
    assert.equal(unloadBlocked(editor), false);

    for (const [open, name, field, initial, edit] of [
        [() => editor.menuAction('insert-shape', 'Customize shape…'), 'shape-dialog', 'shape-text', '', 'Shape draft'],
        [() => byId('insert-table').click(), 'table-dialog', 'table-rows', '3', '4'],
    ]) {
        open();
        const dialog = byId(name);
        assert.equal(unloadBlocked(editor), false);
        editor.input(field, edit);
        assert.equal(unloadBlocked(editor), true);
        editor.input(field, initial);
        assert.equal(unloadBlocked(editor), false);
        editor.input(field, edit);
        dialog.querySelector('[value="cancel"]').click();
        assert.equal(unloadBlocked(editor), false);
        assert.equal(byId(field).value, initial);
    }

    byId('canvas').querySelector('td').click();
    editor.openTableTools();
    byId('table-edit-cell').click();
    assert.equal(unloadBlocked(editor), false);
    editor.input('cell-text', 'Unsent cell');
    assert.equal(unloadBlocked(editor), true);
    const field = byId('cell-text');
    editor.key(field, 'Enter');
    assert.equal(field.readOnly, true);
    byId('next').click();
    editor.key(field, 'Escape');
    assertSameNode(byId('cell-text'), field);
    pending.resolve(conflict());
    await setImmediate();
    assert.equal(field.readOnly, true);
    assert.equal(field.disabled, false);
    assert.equal(field.value, 'Unsent cell');
    assert.equal(byId('save').disabled, true);
    document.querySelector('.editor-recovery-action button').click();
    const recovery = byId('editor-recovery');
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /text: Unsent cell/);
    assert.match(original.value, /Text: First/);
    recovery.close();
    editor.key(field, 'Escape');
    assert.equal(unloadBlocked(editor), false);
    document.querySelector('.editor-recovery-action button').click();
    assert.match(local.value, /text: Unsent cell/);
    assert.match(original.value, /Text: First/);
    assert.deepEqual(requests, [get, postEdit('v1', 'tableText', 0, {
        shape: 8, row: 0, column: 0, text: 'Unsent cell',
    })]);
});

test('Slides edits cells of a nested table while hiding unavailable object commands', async t => {
    const data = groupedRevision('v1');
    const grouped = data.deck.slides[0].shapes[0];
    grouped.paragraphs = [];
    grouped.table = { canEdit: true, columns: [50], rows: [
        { height: 25, cells: [{ column: 0, rowSpan: 1, colSpan: 1, text: 'Before' }] },
    ] };
    const locked = structuredClone(grouped);
    locked.id = 13;
    locked.table.canEdit = false;
    data.deck.slides[0].shapes.push(locked);
    const editor = await openEditor(t, [data, { ...data, version: 'v2', csrfToken: 'token-v2' }]);
    const canvas = editor.byId('canvas');
    assert.equal(canvas.querySelectorAll('.grouped td').length, 2);
    const cell = canvas.querySelector('.grouped td[data-row]');
    assert.equal(canvas.querySelectorAll('.grouped td[data-row]').length, 1);
    assert.equal(rightClick(cell), false);
    const items = slideMenuItems(editor.document);
    assert.ok(items.has('Edit cell'));
    assert.ok(items.has('Insert row above'));
    for (const label of ['Edit text', 'Size and position', 'Delete table', 'Bring to front']) assert.equal(items.has(label), false);
    editor.key(editor.document.activeElement, 'Escape');
    cell.click();
    assert.equal(editor.byId('table-tools-button').disabled, false);
    assert.equal(editor.openTableTools(), true);
    assert.equal(editor.byId('table-tools').hidden, false);
    assert.equal(editor.byId('object-actions').disabled, true);
    assert.match(editor.byId('object-actions').title, /Table tools.*grouped table/);
    assert.equal(canvas.querySelectorAll('.object-handle').length, 0);
    editor.controlValue('table-width', '60');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'tableColumnWidth', 0, { shape: 12, column: 0, width: 60 })]);
    assert.equal(editor.byId('table-position').textContent, 'Row 1, column 1');
    assert.equal(canvas.querySelector('td[data-cell-selected]').dataset.row, '0');
});

test('Slides displays table run typography and native paragraph alignments separately from toolbar state', async t => {
    const data = tableDraftRevision('v1');
    const [cell] = data.deck.slides[0].shapes[1].table.rows[0].cells;
    Object.assign(cell, {
        text: 'First\nline\n\nLast', textColor: '#112233', bold: true,
        format: { bold: false, color: '#AABBCC', fontFamily: 'Georgia', fontSize: 20,
            italic: true, underline: true, align: 'center' },
        textRuns: [{ start: 0, length: 5, bold: false, color: '#AABBCC' },
            { start: 12, length: 4, format: { fontFamily: 'Arial', fontSize: 14, strike: true } }],
        paragraphs: [{ start: 0, length: 10, align: 'center' }, { start: 11, length: 0, align: 'left' },
            { start: 12, length: 4, align: 'right' }],
    });
    const { byId, document } = await openEditor(t, [data]);
    byId('canvas').querySelector('td').click();
    assert.equal(byId('bold').getAttribute('aria-pressed'), 'false');
    assert.equal(byId('italic').getAttribute('aria-pressed'), 'true');
    assert.equal(byId('text-color').value, '#aabbcc');
    assert.equal(document.querySelector('[data-align="center"]').getAttribute('aria-pressed'), 'true');
    byId('present').click();
    assert.equal(byId('bold').disabled, true);
    for (const root of [byId('canvas'), byId('thumbnails')]) {
        const text = root.querySelector('td > div');
        assert.equal(text.textContent, cell.text);
        assert.equal(text.style.color, 'rgb(17, 34, 51)');
        assert.equal(text.style.fontWeight, '700');
        assert.deepEqual([...text.children].map(p => p.style.textAlign), ['center', 'left', 'right']);
        const [first, rest, last] = text.querySelectorAll('span');
        assert.equal(first.style.color, 'rgb(170, 187, 204)');
        assert.equal(first.style.fontWeight, '400');
        assert.equal(first.style.textDecoration, 'underline');
        assert.equal(rest.textContent, '\nline');
        assert.equal(rest.style.fontWeight, '700');
        assert.equal(last.style.textDecoration, 'line-through');
        assert.match(last.style.fontFamily, /Arial/);
        assert.equal(last.style.fontSize, '14cqw');
        assert.equal(last.style.fontStyle, 'normal');
    }
});

test('Slides expands a selection through a merged cell for clipboard and fill', async t => {
    const data = sizedTable('v1');
    const table = data.deck.slides[0].shapes[1].table;
    table.columns.push(20);
    for (const row of table.rows) row.cells.push({ column: 2, rowSpan: 1, colSpan: 1, text: 'End' });
    table.rows[0].cells[0].colSpan = 2;
    table.rows[0].cells.splice(1, 1);
    const updated = structuredClone(data);
    updated.version = 'v2';
    const { byId, requests } = await openEditor(t, [data, updated]);
    const canvas = byId('canvas');
    canvas.querySelector('[data-row="1"][data-column="1"]').click();
    objectClick(canvas.querySelector('[data-row="0"][data-column="2"]'), { shiftKey: true });
    assert.equal(canvas.querySelectorAll('td[data-cell-selected]').length, 5);
    const clipboard = objectClipboard();
    assert.equal(clipboard.dispatch(canvas.querySelector('[data-row="0"][data-column="2"]'), 'copy'), false);
    assert.equal(clipboard.entries.get('text/plain'), 'First\t\tEnd\nLongest entry\tLast\tEnd');
    assert.match(clipboard.entries.get('text/html'), /colspan="2"/);
    const fill = byId('table-fill-home');
    assert.equal(fill.disabled, false);
    fill.focus();
    fill.click();
    byId('editor-color-palette').querySelector('[data-color="#107349"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'tableFill', 0,
        { shape: 8, row: 0, column: 0, rows: 2, columns: 3, color: '#107349' })]);
    assert.equal(canvas.querySelectorAll('td[data-cell-selected]').length, 5);
    assertSameNode(canvas.ownerDocument.activeElement, canvas.querySelector('[data-row="0"][data-column="2"]'));
});

test('Slides copies the pending hex fill and queues keyboard Undo and button Redo in proof order', async t => {
    function table(version, fill) {
        const data = sizedTable(version);
        const slide = data.deck.slides[0];
        slide.slideId = 256;
        const table = slide.shapes[1].table;
        table.canCopy = true;
        for (const { cells } of table.rows) for (const cell of cells) cell.fill = fill;
        return proof(data);
    }

    const fillSave = Promise.withResolvers();
    const undoSave = Promise.withResolvers();
    const { byId, document, key, requests } = await openEditor(t, [table('v1', '#112233'), () => fillSave.promise,
        () => undoSave.promise, table('v4', '#A1B2C3')]);
    const canvas = byId('canvas');
    const first = canvas.querySelector('td');
    first.click();
    key(first, 'a', { ctrlKey: true });
    const clipboard = objectClipboard();
    assert.equal(clipboard.dispatch(document.activeElement, 'copy'), false);
    assert.ok(clipboard.entries.has('application/x-cellbridge-slide-object'));
    clipboard.entries.clear();

    const fill = byId('table-fill-home');
    fill.focus();
    fill.click();
    const hex = byId('editor-color-palette').querySelector('[aria-label="Hex color"]');
    hex.value = '#a1b2c3';
    key(hex, 'Enter');
    assertSameNode(document.activeElement, canvas.querySelector('td[data-cell-selected]:focus'));
    await setImmediate();
    const fillRequest = chained(postEdit('v1', 'tableFill', 0,
        { shape: 8, row: 0, column: 0, rows: 2, columns: 2, color: '#A1B2C3' }));
    assert.deepEqual(requests, [get, fillRequest]);

    assert.equal(clipboard.dispatch(document.activeElement, 'copy'), false);
    assert.equal(clipboard.entries.get('text/plain'), 'First\tSecond\nLongest entry\tLast');
    assert.equal(clipboard.entries.has('application/x-cellbridge-slide-object'), false);
    const html = document.createElement('template');
    html.innerHTML = clipboard.entries.get('text/html');
    assert.deepEqual([...html.content.querySelectorAll('td')].map(cell => cell.style.backgroundColor),
        Array(4).fill('rgb(161, 178, 195)'));
    assert.equal(first.style.backgroundColor, 'rgb(17, 34, 51)');

    assert.equal(byId('undo').disabled, false);
    assert.equal(key(document.activeElement, 'z', { ctrlKey: true }), false);
    assert.equal(byId('redo').disabled, false);
    byId('redo').click();
    assert.deepEqual(requests, [get, fillRequest]);
    fillSave.resolve(Response.json(table('v2', '#A1B2C3')));
    await setImmediate();
    assert.deepEqual(requests, [get, fillRequest, restore('v2')]);
    assert.equal(canvas.querySelector('td').style.backgroundColor, 'rgb(161, 178, 195)');

    undoSave.resolve(Response.json(table('v3', '#112233')));
    await setImmediate();
    assert.deepEqual(requests, [get, fillRequest, restore('v2'), restore('v3')]);
    assert.equal(canvas.querySelector('td').style.backgroundColor, 'rgb(161, 178, 195)');
});

test('Slides copies the requested fill only inside the pending range from Table tools', async t => {
    const pending = Promise.withResolvers();
    const data = tableDraftRevision('v1');
    const saved = structuredClone(data);
    Object.assign(saved, { version: 'v2', csrfToken: 'token-v2' });
    saved.deck.slides[0].shapes[1].table.rows[0].cells[0].fill = '#A1B2C3';
    const editor = await openEditor(t, [data, () => pending.promise]);
    const { byId, document, key } = editor;
    const canvas = byId('canvas');
    const first = canvas.querySelector('td');
    first.click();
    assert.equal(editor.openTableTools(), true);
    const fill = byId('table-fill');
    fill.focus();
    fill.click();
    const hex = byId('editor-color-palette').querySelector('[aria-label="Hex color"]');
    hex.value = '#a1b2c3';
    key(hex, 'Enter');
    assertSameNode(document.activeElement, first);
    const clipboard = objectClipboard();
    assert.equal(clipboard.dispatch(first, 'copy'), false);
    assert.equal(clipboard.entries.get('text/plain'), 'First');
    assert.equal(clipboard.dispatch(canvas, 'copy'), false);
    assert.equal(clipboard.entries.get('text/plain'), 'First\tSecond');
    const html = document.createElement('template');
    html.innerHTML = clipboard.entries.get('text/html');
    assert.deepEqual([...html.content.querySelectorAll('td')].map(cell => cell.style.backgroundColor), ['rgb(161, 178, 195)', '']);
    pending.resolve(Response.json(saved));
    await setImmediate();
    assert.equal(canvas.querySelector('td').style.backgroundColor, 'rgb(161, 178, 195)');
});

for (const outcome of ['rejected', 'unchanged', 'without proof']) {
    test(`Slides discards queued Undo after a table fill returns ${outcome}`, async t => {
        const pending = Promise.withResolvers();
        const initial = tableDraftRevision('v1');
        const prior = proof(tableDraftRevision('v2'));
        const priorCell = prior.deck.slides[0].shapes[1].table.rows[0].cells[0];
        priorCell.fill = '#112233';
        const unproven = tableDraftRevision('v3');
        unproven.deck.slides[0].shapes[1].table.rows[0].cells[0].fill = '#A1B2C3';
        const editor = await openEditor(t, [initial, prior, () => pending.promise]);
        const { byId, requests } = editor;
        byId('canvas').querySelector('td').click();
        editor.controlValue('table-fill-home', '#112233');
        await setImmediate();
        const olderFill = postEdit('v1', 'tableFill', 0,
            { shape: 8, row: 0, column: 0, rows: 1, columns: 1, color: '#112233' });
        assert.deepEqual(requests, [get, olderFill]);

        editor.controlValue('table-fill-home', '#a1b2c3');
        await setImmediate();
        const newFill = chained(postEdit('v2', 'tableFill', 0,
            { shape: 8, row: 0, column: 0, rows: 1, columns: 1, color: '#A1B2C3' }));
        assert.deepEqual(requests, [get, olderFill, newFill]);
        assert.equal(byId('undo').disabled, false);
        byId('undo').click();
        pending.resolve(outcome === 'rejected' ? Response.json({ error: 'Rejected' }, { status: 422 }) :
            Response.json(outcome === 'unchanged' ? prior : unproven));
        await setImmediate();
        assert.deepEqual(requests, [get, olderFill, newFill]);
        assert.equal(byId('undo').disabled, outcome === 'without proof');
        assert.equal(byId('canvas').querySelector('td').style.backgroundColor,
            outcome === 'without proof' ? 'rgb(161, 178, 195)' : 'rgb(17, 34, 51)');
    });
}

test('Slides addresses a merged cell by its origin and reports a conflicted range format', async t => {
    const data = sizedTable('v1');
    const rows = data.deck.slides[0].shapes[1].table.rows;
    rows[0].cells[0].rowSpan = 2;
    rows[1].cells.shift();
    const saved = structuredClone(data);
    saved.version = 'v2';
    saved.csrfToken = 'token-v2';
    saved.deck.slides[0].shapes[1].table.rows[0].cells[0].format = { align: 'right' };
    const { byId, document, key, requests } = await openEditor(t, [data, saved, conflict()]);
    const canvas = byId('canvas');
    canvas.querySelector('td[data-row="1"]').click();
    key(document.activeElement, 'ArrowLeft');
    document.querySelector('[data-align="right"]').click();
    await setImmediate();
    assertSameNode(document.activeElement, canvas.querySelector('td'));
    key(document.activeElement, 'ArrowRight', { shiftKey: true });
    byId('strike').click();
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'tableTextFormat', 0, { shape: 8, row: 0, column: 0, tableFormat: { align: 'right' } }),
        postEdit('v2', 'tableTextFormat', 0,
            { shape: 8, row: 0, column: 0, rows: 2, columns: 2, tableFormat: { strike: true } })]);
    assert.equal(byId('bold').disabled, true);
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /rows: 2\ncolumns: 2\nstrike: true/);
    assert.match(original.value, /First cell: First\nstrike: false/);
});

test('Slides renders table heading styles, bands and direct overrides', async t => {
    const data = revision('v1');
    const cell = (text, fill, extra) => ({ column: 0, rowSpan: 1, colSpan: 1, text, fill, ...extra });
    data.deck.slides[0].shapes.push({
        ...shape([]), id: 8, table: { canEdit: true, columns: [50], rows: [
            { height: 15, cells: [cell('Plain\nHeading', '#204060', {
                textColor: '#faf1e8', bold: true, borderColors: ['#345678', '#00000000', '#faf1e8', '#faf1e8'],
                textRuns: [{ start: 0, length: 5, bold: false, color: '#010203' }],
            })] },
            { height: 15, cells: [cell('Body', '#a6b3bf', { textColor: '#172635' })] },
            { height: 15, cells: [cell('Clear', '#00000000')] },
        ] },
    });
    const editor = await openEditor(t, [data]);
    const [header, band, clear] = editor.byId('canvas').querySelectorAll('td');
    assert.equal(header.style.backgroundColor, 'rgb(32, 64, 96)');
    assert.equal(header.style.borderLeftColor, 'rgb(52, 86, 120)');
    assert.equal(header.style.borderRightColor, 'rgba(0, 0, 0, 0)');
    assert.equal(header.firstChild.style.color, 'rgb(250, 241, 232)');
    assert.equal(header.firstChild.style.fontWeight, '700');
    const override = header.querySelector('span');
    assert.equal(override.textContent, 'Plain');
    assert.equal(override.style.color, 'rgb(1, 2, 3)');
    assert.equal(override.style.fontWeight, '400');
    assert.equal(header.textContent, 'Plain\nHeading');
    assert.equal(band.style.backgroundColor, 'rgb(166, 179, 191)');
    assert.equal(clear.style.backgroundColor, 'rgba(0, 0, 0, 0)');
    assert.equal(editor.byId('unsupported').hidden, true);
});

test('Slides sends applicable shape fields and raw picture data through the same revision path', async t => {
    const original = revision('v1');
    const drawn = revision('v2');
    const pictured = revision('v3');
    const inserted = { ...shape(['Callout']), id: 9 };
    drawn.deck.slides[0].shapes.push(inserted);
    pictured.deck.slides[0].shapes.push(inserted, { ...shape([]), id: 10, drawing: { image: 0 } });
    const existing = 'data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';
    for (const data of [original, drawn, pictured]) {
        const index = Number(data === pictured);
        data.deck.images = index ? ['data:image/png;base64,' + picture, existing] : [existing];
        data.deck.slides[1].shapes.push({ ...shape([]), id: 8, drawing: { image: index } });
    }
    const editor = await openEditor(t, [original, proof(drawn), proof(pictured),
        proof({ ...drawn, version: 'v4', csrfToken: 'token-v4' }), proof({ ...original, version: 'v5' })]);
    const existingImage = editor.byId('thumbnails').children[1].querySelector('img');
    editor.menuAction('insert-shape', 'Customize shape…');
    assert.equal(editor.byId('shape-type').value, 'rect');
    assert.equal(editor.byId('shape-fill').disabled, false);
    editor.controlValue('shape-type', 'textBox');
    assert.equal(editor.byId('shape-fill').disabled, true);
    editor.byId('shape-dialog').querySelector('[value="cancel"]').click();
    editor.menuAction('insert-shape', 'Customize shape…');
    assert.equal(editor.byId('shape-type').value, 'rect');
    assert.equal(editor.byId('shape-fill').disabled, false);
    editor.controlValue('shape-type', 'ellipse');
    editor.byId('shape-text').value = 'Callout';
    editor.byId('shape-fill').value = '#123abc';
    editor.byId('shape-dialog').querySelector('[value="apply"]').click();
    await setImmediate();
    assert.equal(editor.byId('shape-dialog').open, false);
    assert.equal(editor.document.querySelector('#canvas [data-selected]').getAttribute('aria-label'), 'Shape 2');

    const window = editor.document.defaultView;
    editor.byId('insert-image').click();
    const input = editor.byId('image-file');
    Object.defineProperty(input, 'files', {
        value: [pictureFile(window)],
    });
    input.dispatchEvent(new window.Event('change', { bubbles: true }));
    for (let i = 0; i < 8 && editor.requests.length < 3; i++) await setImmediate();
    await setImmediate();

    assert.deepEqual(editor.requests, [get,
        postEdit('v1', 'insertShape', 0, { type: 'ellipse', text: 'Callout', color: '#123ABC' }),
        chained(postEdit('v2', 'insertImage', 0, { data: picture }))]);
    assert.equal(editor.byId('canvas').querySelector('[data-selected] img').src, pictured.deck.images[0]);
    assert.ok(existingImage.isConnected);
    assert.equal(existingImage.src, existing);
    editor.byId('next').click();
    assert.equal(editor.byId('canvas').querySelector('img').src, existing);
    editor.byId('undo').click();
    await setImmediate();
    assert.equal(editor.byId('position').value, 'Slide 2 of 2');
    assert.equal(editor.byId('canvas').querySelector('img').src, existing);
    assert.deepEqual(editor.requests.at(-1), restore('v3'));
    editor.byId('previous').click();
    assert.deepEqual(editor.values().at(-1), 'Callout');
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v4', 'v2'));
    assert.equal(editor.values().length, 3);
});

test('Slides skips the fresh read when the original view has no merge scope', async t => {
    const original = revision('v1');
    delete original.mergeScope;
    const editor = await openEditor(t, [original, conflict]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title'))]);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides stops after a second conflict', async t => {
    const editor = await openEditor(t, [revision('v1'), conflict, revision('v2'), conflict]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();
    editor.save();
    editor.hide();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get, post('v2', change(0, 'Local title'))]);
    assert.equal(editor.values()[0], 'Local title');
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
});

test('Slides retains the merged view when the retry response is lost', async t => {
    const fresh = revision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide']);
    const editor = await openEditor(t, [revision('v1'), conflict, fresh, () => Promise.reject(new TypeError('Connection lost'))]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();
    editor.save();
    editor.hide();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get, post('v2', change(0, 'Local title'))]);
    assert.deepEqual(editor.values(), ['Local title', 'Remote detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.match(editor.byId('message').textContent, /may have saved your changes/);
});

test('Slides stops after a lost response', async t => {
    const editor = await openEditor(t, [revision('v1'), () => Promise.reject(new TypeError('Connection lost'))]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();
    editor.save();
    editor.hide();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title'))]);
    assert.equal(editor.values()[0], 'Local title');
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.match(editor.byId('message').textContent, /may have saved your changes/);
});
