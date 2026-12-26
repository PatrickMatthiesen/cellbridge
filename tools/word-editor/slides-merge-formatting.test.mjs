import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode } from './test-assets.mjs';
import {
    shape, revision, conflict, get, change, post, postEdit, proof, chained, restore, identifiedRevision,
    placeholderShape, withAppendedSlide, openEditor, slideCommands, unloadBlocked, slideMenuItems,
    rightClick, presenceRevision, formatFingerprint,
} from './slides-merge.fixture.mjs';

test('Slides formats the active paragraph on the canvas, thumbnail and presentation', async t => {
    const original = revision('v1');
    const saved = revision('v2');
    const initial = { bold: false, italic: false, fontSize: 24, color: '#31567a', align: 'center' };
    const format = { bold: true, italic: true, underline: true, strike: true, fontFamily: 'Arial',
        list: 'number', fontSize: 37.25, color: '#BC1234', align: 'right' };
    original.deck.slides[0].shapes[0].paragraphs[1].format = initial;
    saved.deck.slides[0].shapes[0].paragraphs[1].format = format;
    const editor = await openEditor(t, [original, saved]);
    const [title, detail] = editor.fields();
    const size = editor.byId('font-size');
    const color = editor.byId('text-color');
    const right = editor.document.querySelector('[data-align="right"]');

    assert.equal(size.disabled, true);
    detail.focus();
    detail.setSelectionRange(1, 4, 'backward');
    assert.equal(size.value, '24');
    assert.equal(color.value, initial.color);
    assert.equal(editor.document.querySelector('[data-align="center"]').getAttribute('aria-pressed'), 'true');
    assert.equal(editor.key(detail, 'b', { ctrlKey: true }), false);
    assert.equal(editor.key(detail, 'i', { metaKey: true }), false);
    assert.equal(editor.key(detail, 'u', { ctrlKey: true }), false);
    editor.byId('strike').click();
    editor.controlValue('font-family', 'Arial');
    editor.byId('bullets').click();
    assert.equal(detail.parentElement.dataset.list, 'bullet');
    editor.byId('numbering').click();
    assert.equal(editor.byId('bullets').getAttribute('aria-pressed'), 'false');
    assert.equal(editor.byId('numbering').getAttribute('aria-pressed'), 'true');
    size.focus();
    size.value = '401';
    editor.key(size, 'Enter');
    assert.equal(size.value, '24');
    size.value = '37.25';
    editor.key(size, 'Enter');
    editor.controlValue('text-color', '#bc1234');
    right.click();
    assertSameNode(editor.document.activeElement, detail);
    assert.deepEqual([detail.selectionStart, detail.selectionEnd, detail.selectionDirection], [1, 4, 'backward']);
    assert.equal(right.getAttribute('aria-pressed'), 'true');
    assert.equal(color.parentElement.style.getPropertyValue('--text-color'), '#bc1234');
    assert.equal(title.parentElement.style.fontWeight, '400');
    assert.equal(title.parentElement.style.textAlign, 'left');

    const thumb = editor.document.querySelectorAll('#thumbnails button:first-child p')[1];
    editor.byId('present').click();
    assert.equal(size.disabled, true);
    const presented = editor.byId('canvas').querySelectorAll('p')[1];
    for (const { style, dataset } of [detail.parentElement, thumb, presented]) {
        assert.equal(dataset.list, 'number');
        assert.match(style.fontFamily, /Arial/);
        assert.equal(style.textDecoration, 'underline line-through');
        assert.equal(style.fontWeight, '700');
        assert.equal(style.fontStyle, 'italic');
        assert.equal(style.fontSize, '37.25cqw');
        assert.equal(style.color, 'rgb(188, 18, 52)');
        assert.equal(style.textAlign, 'right');
    }

    editor.byId('exit').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(1, 'Detail', format))]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides can apply the displayed size to a mixed paragraph and undo or redo before saving', async t => {
    const original = revision('v1');
    const saved = revision('v2');
    const source = original.deck.slides[0].shapes[0].paragraphs[0];
    source.format = saved.deck.slides[0].shapes[0].paragraphs[0].format = { fontSize: 21, color: '#E12645' };
    source.mixed = true;
    source.mixedProperties = ['fontSize'];
    const editor = await openEditor(t, [original, saved]);
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(2, 2);
    const mixed = editor.byId('format-mixed');
    assert.equal(mixed.textContent, 'Mixed formatting');
    assert.match(mixed.title, /whole paragraph.*mixed property.*saved.*Undo cannot restore/);

    editor.controlValue('font-size', '21');
    assert.equal(editor.byId('save-status').textContent, 'Unsaved changes');
    editor.byId('undo').click();
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    editor.byId('redo').click();
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { fontSize: 21 }))]);
    assert.equal(mixed.textContent, '');
    assert.equal(editor.byId('undo').disabled, true);
    assertSameNode(editor.document.activeElement, field);
    assert.equal(field.selectionStart, 2);
});

test('Slides autosave blocks undo across saved mixed formatting and preserves later edits', async t => {
    const pending = Promise.withResolvers();
    const original = revision('v1');
    const saved = revision('v2', ['Title', 'Older detail', 'Footer', 'Another slide']);
    Object.assign(original.deck.slides[0].shapes[0].paragraphs[0], {
        mixed: true, mixedProperties: ['fontSize', 'color'],
    });
    Object.assign(saved.deck.slides[0].shapes[0].paragraphs[0], {
        format: { fontSize: 32 }, mixed: true, mixedProperties: ['color'],
    });
    const editor = await openEditor(t, [original, () => pending.promise], { collaboration: true });
    const [field] = editor.fields();
    const undo = editor.byId('undo');
    editor.edit(1, 'Older detail');
    field.focus();
    editor.controlValue('font-size', '32');
    await editor.advance(1500);

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { fontSize: 32 }), change(1, 'Older detail'))]);
    assert.equal(undo.disabled, true);
    editor.key(field, 'z', { ctrlKey: true });
    assert.equal(field.parentElement.style.fontSize, '32cqw');

    editor.controlValue('font-size', '36');
    editor.edit(2, 'Newer footer');
    pending.resolve(Response.json(saved));
    await setImmediate();
    assert.equal(undo.disabled, false);

    undo.click();
    assert.deepEqual(editor.values(), ['Title', 'Older detail', 'Footer']);
    assert.equal(field.parentElement.style.fontSize, '36cqw');
    undo.click();
    assert.equal(field.parentElement.style.fontSize, '32cqw');
    assert.equal(undo.disabled, true);
    assert.equal(editor.byId('save-status').textContent, 'Autosaved');
    editor.key(field, 'z', { ctrlKey: true });
    assert.deepEqual(editor.values(), ['Title', 'Older detail', 'Footer']);
    assert.equal(field.parentElement.style.fontSize, '32cqw');
    await editor.advance(1500);
    assert.equal(editor.requests.length, 2);
    assert.equal(editor.byId('format-mixed').textContent, 'Mixed formatting');
    editor.controlValue('font-size', '32');
    assert.equal(editor.byId('save-status').textContent, 'Autosaved');
    editor.byId('redo').click();
    assert.equal(field.parentElement.style.fontSize, '36cqw');
});

test('Slides keeps earlier text undo after saving uniform bold on a color-mixed paragraph', async t => {
    const original = revision('v1');
    const saved = revision('v2', ['Edited title', 'Detail', 'Footer', 'Another slide']);
    for (const data of [original, saved]) {
        Object.assign(data.deck.slides[0].shapes[0].paragraphs[0], {
            format: { bold: data === saved, fontSize: 24, color: '#FF0000' },
            mixed: true, mixedProperties: ['color'],
        });
    }
    const editor = await openEditor(t, [original, saved]);
    const [field] = editor.fields();
    const undo = editor.byId('undo');
    field.focus();
    editor.controlValue('font-size', '24');
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    editor.edit(0, 'Edited title');
    field.focus();
    editor.byId('bold').click();
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Edited title', { bold: true }))]);
    assert.equal(editor.byId('format-mixed').textContent, 'Mixed formatting');
    assert.equal(undo.disabled, false);
    undo.click();
    assert.equal(field.parentElement.style.fontWeight, '400');
    assert.equal(field.value, 'Edited title');
    undo.click();
    assert.equal(field.value, 'Title');
});

test('Slides keeps saved alignment undo and unsaved character redo for a mixed paragraph', async t => {
    const original = revision('v1');
    const aligned = revision('v2');
    const restored = revision('v3');
    for (const data of [original, aligned, restored]) {
        const [paragraph] = data.deck.slides[0].shapes[0].paragraphs;
        paragraph.mixed = true;
        paragraph.mixedProperties = ['italic'];
        paragraph.format = { align: data === aligned ? 'right' : 'left' };
    }
    const editor = await openEditor(t, [original, aligned, restored]);
    const [field] = editor.fields();
    const undo = editor.byId('undo');
    const redo = editor.byId('redo');
    field.focus();
    editor.document.querySelector('[data-align="right"]').click();
    editor.byId('italic').click();
    undo.click();
    editor.save();
    await setImmediate();
    assert.equal(undo.disabled, false);
    assert.equal(redo.disabled, false);
    assert.equal(field.parentElement.style.textAlign, 'right');

    redo.click();
    assert.equal(field.parentElement.style.fontStyle, 'italic');
    undo.click();
    undo.click();
    assert.equal(field.parentElement.style.textAlign, 'left');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { align: 'right' })),
        post('v2', change(0, 'Title', { align: 'left' }))]);
});

for (const align of ['just', 'justLow', 'dist', 'thaiDist']) {
    test(`Slides previews imported ${align} alignment and restores it with Undo`, async t => {
        const original = revision('v1');
        const aligned = revision('v2');
        const restored = revision('v3');
        for (const data of [original, aligned, restored]) {
            data.deck.slides[0].shapes[0].paragraphs[0].format = { align: data === aligned ? 'left' : align };
        }
        const editor = await openEditor(t, [original, aligned, restored]);
        const [field] = editor.fields();
        const thumb = editor.document.querySelector('#thumbnails button:first-child p');
        const left = editor.document.querySelector('[data-align="left"]');
        const lastLine = align === 'dist' || align === 'thaiDist' ? 'justify' : '';
        field.focus();
        assert.equal(left.getAttribute('aria-pressed'), 'false');
        assert.equal(field.parentElement.style.textAlign, 'justify');
        assert.equal(thumb.style.textAlign, 'justify');
        assert.equal(thumb.style.textAlignLast, lastLine);
        left.click();
        assert.equal(left.getAttribute('aria-pressed'), 'true');
        assert.equal(field.parentElement.style.textAlign, 'left');
        assert.equal(thumb.style.textAlignLast, '');
        editor.save();
        await setImmediate();

        editor.byId('undo').click();
        assert.equal(left.getAttribute('aria-pressed'), 'false');
        assert.equal(field.parentElement.style.textAlign, 'justify');
        assert.equal(thumb.style.textAlign, 'justify');
        assert.equal(thumb.style.textAlignLast, lastLine);
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { align: 'left' })),
            post('v2', change(0, 'Title', { align }))]);
        assert.equal(editor.byId('save-status').textContent, 'Saved');
    });
}

test('Slides preserves an imported font size above the toolbar limit when editing another property', async t => {
    const original = revision('v1');
    const saved = revision('v2');
    const resized = revision('v3');
    const regular = revision('v4');
    for (const data of [original, saved, resized, regular]) {
        const [shape] = data.deck.slides[0].shapes;
        shape.fontSize = 24;
        shape.paragraphs[1].format = {
            fontSize: data === resized || data === regular ? 36 : 450,
            italic: data === saved || data === resized,
        };
    }
    const editor = await openEditor(t, [original, saved, resized, regular]);
    const [title, field] = editor.fields();
    const size = editor.byId('font-size');
    field.focus();
    assert.equal(title.parentElement.style.fontSize, '24cqw');
    assert.equal(field.parentElement.style.fontSize, '450cqw');
    assert.equal(size.value, '');
    assert.equal(size.disabled, false);
    assert.match(size.title, /450 pt.*1 to 400 pt/);
    editor.byId('italic').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(1, 'Detail', { italic: true }))]);
    assert.equal(field.parentElement.style.fontSize, '450cqw');
    assert.equal(size.value, '');
    assert.equal(editor.byId('save-status').textContent, 'Saved');

    editor.controlValue('font-size', '36');
    assert.equal(size.title, '');
    editor.byId('undo').click();
    assert.equal(field.parentElement.style.fontSize, '450cqw');
    assert.equal(size.value, '');
    editor.byId('redo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), post('v2', change(1, 'Detail', { fontSize: 36 })));
    assert.equal(editor.byId('undo').disabled, true);
    editor.byId('undo').click();
    assert.equal(field.parentElement.style.fontSize, '36cqw');
    assert.equal(field.parentElement.style.fontStyle, 'italic');
    editor.byId('italic').click();
    assert.equal(field.parentElement.style.fontStyle, 'normal');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), post('v3', change(1, 'Detail', { italic: false })));
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides rebases formatting without losing text and formatting edited during the save', async t => {
    const firstSave = Promise.withResolvers();
    const secondSave = Promise.withResolvers();
    const first = revision('v2');
    first.deck.slides[0].shapes[0].paragraphs[0].format = { bold: true, color: '#E12645' };
    const second = revision('v3', ['Edited title', 'Detail', 'Footer', 'Another slide']);
    second.deck.slides[0].shapes[0].paragraphs[0].format = { bold: false, italic: true, color: '#E12645' };
    const editor = await openEditor(t, [revision('v1'), () => firstSave.promise, () => secondSave.promise]);
    const [field] = editor.fields();
    field.focus();
    editor.byId('bold').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { bold: true }))]);
    editor.byId('undo').click();
    editor.byId('italic').click();
    editor.edit(0, 'Edited title');
    field.focus();
    field.setSelectionRange(3, 5);
    firstSave.resolve(Response.json(first));
    await setImmediate();

    assert.equal(editor.byId('save-status').textContent, 'Saving…');
    assert.equal(field.value, 'Edited title');
    assert.equal(field.parentElement.style.fontWeight, '400');
    assert.equal(field.parentElement.style.fontStyle, 'italic');
    assert.equal(field.parentElement.style.color, 'rgb(225, 38, 69)');
    assertSameNode(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [3, 5]);
    assert.deepEqual(editor.requests, [get,
        post('v1', change(0, 'Title', { bold: true })),
        post('v2', change(0, 'Edited title', { bold: false, italic: true })),
    ]);
    secondSave.resolve(Response.json(second));
    await setImmediate();
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides treats remote formatting on the same paragraph as a conflict', async t => {
    const remote = revision('v2');
    remote.deck.slides[0].shapes[0].paragraphs[0].format = { italic: true };
    const editor = await openEditor(t, [revision('v1'), conflict, remote]);
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')), get]);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.equal(editor.fields()[0].value, 'Local title');
});

for (const remoteSize of [24, 32]) {
    test(`Slides refuses a retry when a hidden run size changes to ${remoteSize}`, async t => {
        const original = revision('v1');
        const remote = revision('v2');
        const firstRun = { fontSize: 24, color: '#FF0000' };
        for (const data of [original, remote]) {
            const fontSize = data === original ? 36 : remoteSize;
            Object.assign(data.deck.slides[0].shapes[0].paragraphs[0], {
                format: firstRun,
                mixed: true,
                mixedProperties: fontSize === 24 ? ['color'] : ['fontSize', 'color'],
                formatFingerprint: formatFingerprint(firstRun, { fontSize, color: '#0000FF' }),
            });
        }
        const editor = await openEditor(t, [original, conflict, remote]);
        const [field] = editor.fields();
        field.focus();
        editor.controlValue('font-size', '48');
        editor.save();
        await setImmediate();

        assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { fontSize: 48 })), get]);
        assert.equal(editor.byId('save-status').textContent, 'Reload required');
        assert.equal(field.parentElement.style.fontSize, '48cqw');
    });
}

test('Slides uses the saved run formatting fingerprint on the next retry', async t => {
    const original = revision('v1');
    const saved = revision('v2');
    const fresh = revision('v3', ['Title', 'Peer detail', 'Footer', 'Another slide']);
    const retried = revision('v4', ['Local title', 'Peer detail', 'Footer', 'Another slide']);
    for (const data of [original, saved, fresh, retried]) {
        const italic = data !== original;
        const firstRun = { italic, color: '#FF0000' };
        const [paragraph] = data.deck.slides[0].shapes[0].paragraphs;
        Object.assign(paragraph, {
            format: firstRun, mixed: true, mixedProperties: ['color'],
            formatFingerprint: formatFingerprint({ ...firstRun, length: paragraph.text.length - 2 },
                { italic, color: '#0000FF', length: 2 }),
        });
    }
    const editor = await openEditor(t, [original, saved, conflict, fresh, retried]);
    editor.fields()[0].focus();
    editor.byId('italic').click();
    editor.save();
    await setImmediate();
    editor.edit(0, 'Local title');
    editor.save();
    await setImmediate();

    const local = change(0, 'Local title');
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Title', { italic: true })),
        post('v2', local), get, post('v3', local)]);
    assert.deepEqual(editor.values(), ['Local title', 'Peer detail', 'Footer']);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides reconciles remote formatting on a different paragraph of the same shape', async t => {
    const original = revision('v1');
    const remote = revision('v2');
    const saved = revision('v3');
    for (const data of [original, remote, saved]) {
        const [shape] = data.deck.slides[0].shapes;
        const [title, detail, footer] = shape.paragraphs;
        shape.bold = data !== original;
        title.format = { bold: shape.bold };
        detail.format = { bold: false, italic: data === saved };
        footer.format = { bold: false };
    }
    const editor = await openEditor(t, [original, conflict, remote, saved]);
    const [title, detail] = editor.fields();
    detail.focus();
    editor.byId('italic').click();
    editor.save();
    await setImmediate();

    const patch = change(1, 'Detail', { italic: true });
    assert.deepEqual(editor.requests, [get, post('v1', patch), get, post('v2', patch)]);
    assert.equal(title.parentElement.style.fontWeight, '700');
    assert.equal(detail.parentElement.style.fontWeight, '400');
    assert.equal(detail.parentElement.style.fontStyle, 'italic');
    assertSameNode(editor.document.activeElement, detail);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
});

test('Slides refreshes formatting, retains the active paragraph, and disables controls on read-only content', async t => {
    const remote = presenceRevision('v2');
    const readOnly = presenceRevision('v3');
    remote.deck.slides[0].shapes[0].paragraphs[0].format = { italic: true, fontSize: 48 };
    readOnly.deck.slides[0].shapes[0].paragraphs[0] = {
        text: 'Title', readOnly: true, format: { bold: true, align: 'right' },
    };
    const editor = await openEditor(t, [presenceRevision('v1'), remote, readOnly], { collaboration: true });
    const size = editor.byId('font-size');
    editor.fields()[0].focus();
    size.focus();
    size.value = '30';
    await editor.advance(5000, 'v2');
    assert.deepEqual(editor.requests, [get]);
    editor.key(size, 'Escape');
    size.focus();
    await editor.advance(5000, 'v2');
    assertSameNode(editor.document.activeElement, size);
    assert.equal(size.value, '48');
    assert.equal(editor.byId('italic').getAttribute('aria-pressed'), 'true');
    assert.equal(editor.fields()[0].parentElement.style.fontStyle, 'italic');

    await editor.advance(5000, 'v3');
    assert.deepEqual(editor.requests, [get, get, get]);
    assert.equal(size.disabled, true);
    assert.equal(editor.byId('bold').disabled, true);
    assertSameNode(editor.document.activeElement, editor.byId('canvas'));
    const line = editor.byId('canvas').querySelector('p');
    assert.equal(line.style.fontWeight, '700');
    assert.equal(line.style.textAlign, 'right');
});

test('Slides saves formatting on empty appended placeholders and uses their materialized IDs', async t => {
    const first = proof(revision('v3'));
    const second = proof(revision('v4'));
    for (const data of [first, second]) {
        const title = placeholderShape(-1, 4);
        title.paragraphs[0].format = { italic: true, bold: data === first };
        const body = placeholderShape(-2, 2);
        body.paragraphs[0].format = { align: 'center' };
        data.deck.slides.push({ slideId: 259, shapes: [body, title] });
    }
    const editor = await openEditor(t, [revision('v1'), withAppendedSlide(revision('v2')), first, second]);
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
    editor.byId('italic').click();
    editor.fields()[1].focus();
    editor.document.querySelector('[data-align="center"]').click();
    editor.save();
    await setImmediate();
    assert.equal(editor.byId('save-status').textContent, 'Saved');
    editor.fields()[0].focus();
    editor.byId('bold').click();
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 1), chained(post('v2',
        { slide: 2, shape: -1, paragraph: 0, text: '', format: { italic: true } },
        { slide: 2, shape: -2, paragraph: 0, text: '', format: { align: 'center' } })),
    chained(post('v3', { slide: 2, shape: 4, paragraph: 0, text: '', format: { bold: false } }))]);
    assert.equal(editor.byId('save-status').textContent, 'Saved');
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
