import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertNotSameNode, assertSameNode, assertSameNodes, assertSameNodeSet } from './test-assets.mjs';
import {
    shape, revision, conflict, get, change, post, postEdit, proof, chained, restore, firstSlide, secondSlide,
    identifiedRevision, withAppendedSlide, openEditor, assertThumbnailLabel, notesRevision, slideCommands,
    chartPointRevision, unloadBlocked, openPointChart, objectClick, picture, multiObjectRevision, sizedTable,
} from './slides-merge.fixture.mjs';

test('Slides prints each slide from the current deck without notes, edit controls or selection changes', async t => {
    const data = notesRevision('v1', 'Keep these notes private');
    data.deck.slides[1].background = '#fedcba';
    const editor = await openEditor(t, [data]);
    const { document, byId, requests } = editor;
    const window = document.defaultView;
    const field = editor.fields()[0];
    editor.edit(0, 'Updated title');
    field.focus();
    const output = byId('print-slides');
    window.print = () => window.dispatchEvent(new window.Event('beforeprint'));
    byId('print').click();
    assert.equal(output.children.length, 2);
    assert.equal(output.children[0].textContent, 'Updated title');
    assert.equal(output.children[1].textContent, secondSlide[1]);
    assert.equal(output.children[1].firstElementChild.style.backgroundColor, 'rgb(254, 220, 186)');
    assertNoNode(output.querySelector('button, input, textarea, .selectable, .object-frame'));
    window.dispatchEvent(new window.Event('afterprint'));
    assert.equal(output.children.length, 0);
    assertSameNode(document.activeElement, field);
    assert.equal(byId('position').value, 'Slide 1 of 2');
    assert.deepEqual(requests, [get]);
});

test('Slides returns to the initiating Slide Show command and can hide and restore thumbnails', async t => {
    const { document, byId, key } = await openEditor(t, [revision('v1')]);
    const ribbon = document.defaultView.CellBridgeRibbon;
    ribbon.select('View');
    byId('thumbnails-toggle').click();
    assert.equal(byId('thumbnails').hidden, true);
    assert.equal(byId('thumbnails-toggle').getAttribute('aria-pressed'), 'false');
    byId('next').click();
    ribbon.select('Slide Show');
    const current = document.querySelector('[data-command-ref="present"]');
    current.focus();
    current.click();
    assert.equal(byId('position').value, 'Slide 2 of 2');
    key(byId('canvas'), 'Escape');
    assertSameNode(document.activeElement, current);
    byId('present-first').click();
    assert.equal(byId('position').value, 'Slide 1 of 2');
    byId('exit').click();
    assertSameNode(document.activeElement, byId('present-first'));
    ribbon.select('View');
    byId('thumbnails-toggle').click();
    assert.equal(byId('thumbnails').hidden, false);
    assert.equal(byId('thumbnails-toggle').getAttribute('aria-pressed'), 'true');
});

test('Slides palette navigates by number, live title and section without losing text or notes', async t => {
    const data = notesRevision('v1');
    data.deck.slides[0].shapes.unshift({ ...shape(['Body before title']), id: 2 });
    data.deck.slides[0].shapes[1].placeholder = 'Title';
    data.deck.slides[1].sectionName = 'Forecast';
    const editor = await openEditor(t, [data], { observeThumbnails: true });
    const { document, byId } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'Private draft');
    editor.edit(1, 'Updated title');
    const field = editor.fields()[1];
    field.focus();
    field.setSelectionRange(2, 5);
    const { destinations, suggested, command } = slideCommands(document);
    assert.deepEqual(destinations.map(item => item.label), ['Slide 1 · Updated title', 'Slide 2 · Second slide']);
    assert.equal(destinations[1].description, 'Forecast');
    assert.match(destinations[1].aliases, /section Forecast/);
    assert.ok(suggested.includes('bold'));
    assert.equal(command('copy-object'), undefined, 'Title placeholders cannot be copied.');
    destinations[0].run();
    assertSameNode(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 5]);
    destinations[1].run();
    assertSameNode(document.activeElement, byId('thumbnails').children[1]);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.equal(byId('notes-text').value, '');
    destinations[0].run();
    assert.equal(editor.fields()[1].value, 'Updated title');
    assert.equal(byId('notes-text').value, 'Private draft');
    editor.fields()[0].focus();
    assert.match(slideCommands(document).command('copy-object').reason, /Save pending edits/);
    assert.equal(byId('save-status').textContent, 'Unsaved changes');
    assert.deepEqual(editor.requests, [get]);
});

test('Slides palette keeps navigation available in read-only presentations', async t => {
    const data = notesRevision('v1');
    data.canEdit = false;
    data.deck.slides[1].shapes = [];
    const { document, byId, requests } = await openEditor(t, [data], { status: 'Read-only' });
    const { items, destinations, reason, suggested } = slideCommands(document);
    assert.deepEqual(items, destinations);
    assert.ok(suggested.includes(byId('notes-toggle')));
    assert.match(reason(byId('change-slide-layout')), /read-only/);
    assert.equal(destinations[1].label, 'Slide 2');
    destinations[1].run();
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.deepEqual(requests, [get]);
});

test('Slides palette offers only applicable layouts and uses the selected slide for edits', async t => {
    const initial = identifiedRevision('v1');
    initial.deck.slides[1].canChangeLayout = true;
    const { document, byId, requests } = await openEditor(t, [initial, proof(identifiedRevision('v2'))],
        { collaboration: true });
    const first = slideCommands(document);
    assert.ok(first.suggested.includes(byId('duplicate-slide')));
    assert.equal(first.command('delete-slide').disabled, false);
    assert.equal(first.command('change-layout-titleContent'), undefined);
    assert.match(first.reason(byId('change-slide-layout')), /PowerPoint/);
    first.destinations[1].run();
    first.command('insert-layout-titleContent').run();
    first.command('delete-slide').run();
    assert.deepEqual(requests, [get]);
    slideCommands(document).command('change-layout-titleContent').run();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'slideLayout', 1, { type: 'titleContent' })]);
});

test('Slides palette suggests table tools and explains unavailable cell actions', async t => {
    const { document, byId, requests } = await openEditor(t, [sizedTable('v1')]);
    assert.match(slideCommands(document).reason(byId('table-edit-cell')), /Select an editable table cell/);
    byId('canvas').querySelector('td[data-column="1"][data-row="1"]').click();
    const { suggested, items, reason } = slideCommands(document);
    assert.ok(suggested.includes(byId('table-edit-cell')));
    assert.ok(!items.some(item => item.label === 'Edit cell'));
    assert.match(reason(document.querySelector('[data-table-command="tableMerge"]')), /at least two cells/);
    byId('table-edit-cell').click();
    assert.equal(byId('cell-text').value, 'Last');
    assert.deepEqual(requests, [get]);
});

test('Slides palette switches from object size and text to alignment on multiple selection', async t => {
    const positions = [{ shape: 1, x: 10, y: 20 }, { shape: 8, x: 10, y: 36 }];
    const editor = await openEditor(t, [multiObjectRevision('v1'), proof(multiObjectRevision('v2', ...positions))]);
    const { document, byId, requests } = editor;
    const [first, second] = byId('canvas').querySelectorAll('.selectable');
    first.focus();
    const single = slideCommands(document);
    assert.equal(document.defaultView.CellBridgeRibbon.commands.get('object-bounds').execute(), true);
    const dialog = byId('object-bounds-dialog');
    assert.ok(dialog.open);
    assertSameNode(document.activeElement, dialog.querySelector('input:enabled'));
    dialog.close();
    assertSameNode(document.activeElement, first);
    single.command('edit-object-text').run();
    assertSameNode(document.activeElement, editor.fields()[0]);
    objectClick(second, { shiftKey: true });
    const multiple = slideCommands(document);
    assert.equal(document.defaultView.CellBridgeRibbon.commands.get('object-bounds').isDisabled(), true);
    assert.ok(multiple.suggested.includes('align-left'));
    multiple.command('align-left').run();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'moveObjects', 0, { positions })]);
});

test('Slides notes show for the selected slide and stay private in presentation mode', async t => {
    const privateText = '<b>Internal agenda</b>';
    const editor = await openEditor(t, [notesRevision('v1', privateText)]);
    const { byId, document } = editor;
    const toggle = byId('notes-toggle');
    const pane = byId('notes-pane');
    assert.equal(pane.hidden, true);

    toggle.click();
    const first = byId('notes-text');
    assert.equal(toggle.getAttribute('aria-expanded'), 'true');
    assertSameNode(document.activeElement, first);
    assert.equal(first.value, privateText);
    assertNoNode(pane.querySelector('b'));
    assert.equal(editor.key(first, 'Enter'), true);

    byId('next').click();
    const second = byId('notes-text');
    assertNotSameNode(first, second);
    assert.equal(second.value, '');
    assert.equal(second.readOnly, false);
    assert.equal(byId('notes-heading').textContent, 'Speaker notes for slide 2');
    byId('previous').click();

    byId('present').click();
    assert.equal(pane.hidden, true);
    assert.equal(toggle.hidden, true);
    assert.equal(toggle.getAttribute('aria-expanded'), 'false');
    assert.doesNotMatch(byId('canvas').textContent, /Internal agenda/);
    assert.doesNotMatch(byId('thumbnails').textContent, /Internal agenda/);
    byId('exit').click();
    assert.equal(pane.hidden, false);
    assert.equal(byId('notes-text').value, privateText);
    editor.key(byId('notes-text'), 'Escape');
    assert.equal(pane.hidden, true);
    assertSameNode(document.activeElement, toggle);
    assert.deepEqual(editor.requests, [get]);
});

test('Slides autosaves canvas text and speaker notes on successive revisions', async t => {
    const savedCanvas = notesRevision('v2');
    savedCanvas.deck.slides[0].shapes[0].paragraphs[0].text = 'Updated canvas text';
    const savedNotes = notesRevision('v3', '');
    savedNotes.deck.slides[0].shapes[0].paragraphs[0].text = 'Updated canvas text';
    const editor = await openEditor(t, [notesRevision('v1'), savedCanvas, proof(savedNotes),
        proof({ ...savedCanvas, version: 'v4' })], { collaboration: true });
    const { byId } = editor;
    byId('notes-toggle').click();
    const field = editor.fields()[0];
    editor.edit(0, 'Updated canvas text');
    editor.input('notes-text', '');
    assert.equal(byId('save-status').textContent, 'Unsaved changes');

    await editor.advance(1500);
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Updated canvas text'))]);
    await editor.advance(1500);
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Updated canvas text')),
        postEdit('v2', 'slideNotes', 0, { slideId: 256, text: '' })]);
    assert.equal(byId('notes-text').value, '');
    assert.equal(byId('save-status').textContent, 'Autosaved');
    assertSameNode(editor.fields()[0], field);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v3'));
    assert.equal(byId('notes-text').value, 'Internal agenda');
    byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
});

test('Slides queues text typed during a notes save above the saved notes and leaves drafts alone', async t => {
    const pending = Promise.withResolvers();
    const text = notesRevision('v3', 'Cue');
    text.deck.slides[0].shapes[0].paragraphs[0].text = 'Changed while saving';
    const editor = await openEditor(t, [notesRevision('v1'), () => pending.promise, proof(text),
        proof(notesRevision('v4', 'Cue')), proof(notesRevision('v5')), proof(notesRevision('v6', 'Cue'))]);
    const { byId } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'Cue');
    editor.save();
    await setImmediate();
    editor.edit(0, 'Changed while saving');
    assert.equal(byId('undo').disabled, true);
    pending.resolve(Response.json(proof(notesRevision('v2', 'Cue'))));
    await setImmediate();
    byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
    assert.equal(byId('notes-text').value, 'Cue');
    editor.key(byId('notes-text'), 'z', { ctrlKey: true });
    await setImmediate();
    assert.equal(byId('notes-text').value, 'Internal agenda');
    editor.key(byId('notes-text'), 'y', { ctrlKey: true });
    await setImmediate();
    assert.equal(byId('notes-text').value, 'Cue');
    editor.input('notes-text', 'Unsubmitted');
    assert.equal(editor.key(byId('notes-text'), 'z', { ctrlKey: true }), true);
    byId('undo').click();
    await setImmediate();
    assert.equal(byId('notes-text').value, 'Unsubmitted');
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideNotes', 0, { slideId: 256, text: 'Cue' }),
        chained(post('v2', change(0, 'Changed while saving'))), chained(post('v3', change(0, 'First slide'))),
        restore('v4', 'v2'), restore('v5')]);
});

test('Slides keeps notes drafts bound to slide IDs when typing and navigating during a save', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [
        notesRevision('v1'), () => pending.promise, notesRevision('v3', 'Revised agenda'),
        notesRevision('v4', 'Revised agenda', 'Speaker cue'),
    ]);
    const { byId } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'First draft');
    editor.key(byId('notes-text'), 's', { ctrlKey: true });
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Saving…');
    editor.input('notes-text', 'Revised agenda');
    byId('next').click();
    assert.equal(byId('notes-text').value, '');
    editor.input('notes-text', 'Speaker cue');

    pending.resolve(Response.json(notesRevision('v2', 'First draft')));
    await setImmediate();
    assert.deepEqual(editor.requests, [get,
        postEdit('v1', 'slideNotes', 0, { slideId: 256, text: 'First draft' }),
        postEdit('v2', 'slideNotes', 0, { slideId: 256, text: 'Revised agenda' }),
        postEdit('v3', 'slideNotes', 1, { slideId: 257, text: 'Speaker cue' })]);
    assert.equal(byId('notes-text').value, 'Speaker cue');
    byId('previous').click();
    assert.equal(byId('notes-text').value, 'Revised agenda');
    assert.equal(byId('save-status').textContent, 'Saved');
});

test('Slides keeps conflicted notes available to copy without overwriting another revision', async t => {
    const editor = await openEditor(t, [notesRevision('v1'), conflict()]);
    const { byId, document } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'Keep this draft');
    byId('next').click();
    editor.save();
    await setImmediate();

    byId('previous').click();
    assert.equal(byId('notes-text').value, 'Keep this draft');
    assert.equal(byId('notes-text').readOnly, true);
    assert.equal(byId('save-status').textContent, 'Reload required');
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Slide 1 · Speaker notes\nKeep this draft/);
    assert.match(original.value, /Slide 1 · Speaker notes\nInternal agenda/);
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideNotes', 0, { slideId: 256, text: 'Keep this draft' })]);
});

test('Slides retries a rejected notes save without moving the draft to the selected slide', async t => {
    const refused = Response.json({ error: 'Speaker notes could not be saved.' }, { status: 422 });
    const editor = await openEditor(t, [notesRevision('v1'), refused, notesRevision('v2', 'Retry this')]);
    const { byId } = editor;
    byId('notes-toggle').click();
    editor.input('notes-text', 'Retry this');
    editor.save();
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Save failed');
    assert.equal(byId('notes-text').value, 'Retry this');
    byId('next').click();
    byId('retry').click();
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Saved');
    assert.equal(byId('notes-text').value, '');
    const request = postEdit('v1', 'slideNotes', 0, { slideId: 256, text: 'Retry this' });
    assert.deepEqual(editor.requests, [get, request, request]);
});

test('Slides refreshes clean notes when a coauthor saves new notes', async t => {
    const original = Object.assign(notesRevision('v1'), { presenceScope: 'presence-deck' });
    const remote = Object.assign(notesRevision('v2', 'New presenter cue'), { presenceScope: 'presence-deck' });
    const editor = await openEditor(t, [original, remote], { collaboration: true });
    const { byId, document } = editor;
    byId('notes-toggle').click();
    const oldField = byId('notes-text');
    await editor.advance(5000, 'v2');
    const newField = byId('notes-text');
    assertNotSameNode(newField, oldField);
    assertSameNode(document.activeElement, newField);
    assert.equal(newField.value, 'New presenter cue');
    assert.deepEqual(editor.requests, [get, get]);
});

test('Slides shows read-only notes and a message when notes are unavailable', async t => {
    const data = notesRevision('v1');
    data.canEdit = false;
    delete data.deck.slides[1].notes;
    const { byId, requests } = await openEditor(t, [data], { status: 'Read-only' });
    byId('notes-toggle').click();
    assert.equal(byId('notes-text').value, 'Internal agenda');
    assert.equal(byId('notes-text').readOnly, true);
    byId('next').click();
    assert.equal(byId('notes-text').hidden, true);
    assert.match(byId('notes-status').textContent, /PowerPoint/);
    assert.deepEqual(requests, [get]);
});

test('Slides renders pictures only for visible and selected thumbnails, including during presentation', async t => {
    const data = revision('v1');
    const picture = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jPscAAAAASUVORK5CYII=';
    data.deck.images = [picture];
    for (const slide of data.deck.slides) {
        slide.shapes.push({ ...shape([]), id: 2, drawing: { image: 0, rotation: 0 } });
    }
    data.deck.slides.push({ shapes: [shape(['Last slide'])] });
    const editor = await openEditor(t, [data], { observeThumbnails: true });
    const { byId, thumbnail, thumbnailObserver: observer } = editor;
    const rail = byId('thumbnails');
    const [first, second, last] = rail.children;
    const canvas = byId('canvas');

    assertSameNode(observer.root, rail);
    assertSameNodes([...observer.targets], [first, second, last]);
    assert.equal(rail.querySelectorAll('img').length, 1);
    assert.equal(thumbnail(1), '');
    assertThumbnailLabel(second, 2);
    for (const img of [first.querySelector('img'), canvas.querySelector('img')]) {
        assert.equal(img.getAttribute('src'), picture);
        assert.equal(img.getAttribute('decoding'), 'async');
    }

    observer.show(second, true);
    assert.equal(thumbnail(1), 'Another slide');
    assertThumbnailLabel(second, 2);
    observer.show(second, false);
    assert.equal(thumbnail(1), '');
    observer.show(first, false);
    assert.equal(thumbnail(0), 'TitleDetailFooter');

    last.focus();
    last.click();
    assert.equal(last.getAttribute('aria-current'), 'true');
    assert.equal(thumbnail(0), '');
    assert.equal(thumbnail(2), 'Last slide');
    assert.deepEqual(editor.values(), ['Last slide']);
    byId('present').click();
    editor.key(canvas, 'ArrowLeft');
    assert.equal(byId('position').value, 'Slide 2 of 3');
    assert.equal(canvas.querySelector('p').textContent, 'Another slide');
    assert.equal(thumbnail(1), 'Another slide');
    assert.equal(thumbnail(2), '');
    byId('exit').click();
    assert.deepEqual(editor.values(), ['Another slide']);
});

test('Slides reveals the current thumbnail within the rail on navigation and resize', async t => {
    let resizeRail;
    const editor = await openEditor(t, [revision('v1')], {
        onObserveResize(target, callback) {
            if (target.id === 'thumbnails') resizeRail = callback;
        },
    });
    const { byId } = editor;
    const rail = byId('thumbnails');
    const stage = byId('canvas').parentElement;
    const [first, second] = rail.children;
    Object.defineProperties(rail, {
        clientWidth: { value: 120 },
        clientHeight: { value: 80 },
    });
    rail.getBoundingClientRect = () => ({ left: 10, top: 20 });
    first.getBoundingClientRect = () => ({ left: 10 - rail.scrollLeft, right: 110 - rail.scrollLeft, top: 20, bottom: 100 });
    second.getBoundingClientRect = () => ({ left: 110 - rail.scrollLeft, right: 210 - rail.scrollLeft, top: 20, bottom: 100 });
    stage.scrollLeft = 52;
    stage.scrollTop = 34;
    byId('next').click();
    assert.equal(rail.scrollLeft, 80);
    assert.deepEqual([stage.scrollLeft, stage.scrollTop], [52, 34]);
    rail.scrollLeft = 0;
    editor.key(byId('next'), 'ArrowRight');
    assert.equal(rail.scrollLeft, 0);
    resizeRail();
    assert.deepEqual([rail.scrollLeft, stage.scrollLeft, stage.scrollTop], [80, 52, 34]);
});

const projectedChart = {
    kind: 'column', title: 'Water use', labels: ['North', 'South'],
    format: '0.0" L"', legend: true,
    series: [{ name: 'Measured', values: [25.5, 0] }, { name: 'Budget', values: [30, null] }],
};

test('Slides uses chart shape geometry in all slide views and opens the saved chart values', async t => {
    const data = revision('v1');
    data.canEdit = false;
    data.deck.slides[0].shapes.push({
        ...shape([]), id: 8, x: 10, y: 20, width: 60, height: 40,
        chart: { ...projectedChart, start: {}, end: {} },
    });
    const { byId, document, key, requests } = await openEditor(t, [data], { status: 'Read-only' });
    const canvas = byId('canvas');
    const box = canvas.querySelector('.shape-chart');
    const graphic = box.querySelector('svg');
    const thumbnail = byId('thumbnails').querySelector('.shape-chart');
    assert.deepEqual([box.style.left, box.style.top, box.style.width, box.style.height], ['10%', '20%', '60%', '40%']);
    assert.equal(graphic.getAttribute('viewBox'), '0 0 150 100');
    assert.match(graphic.getAttribute('aria-label'), /Water use.*Column chart.*Saved chart data/);
    assert.doesNotMatch(graphic.textContent, /Saved chart data/);
    assert.equal(thumbnail.querySelector('svg').outerHTML, graphic.outerHTML);
    assertNoNode(thumbnail.querySelector('button'));
    assert.equal(box.matches('.selectable'), false);

    const button = box.querySelector('button');
    assert.equal(button.getAttribute('aria-label'), 'Chart data for ' + projectedChart.title);
    assert.ok(box.classList.contains('chart-has-action'));
    button.focus();
    assertSameNode(document.activeElement, button);
    assert.equal(key(button, 'Enter'), true);
    button.click();
    const pane = byId('chart-pane');
    assert.equal(pane.hidden, false);
    assert.ok(pane.matches('main > aside'));
    assert.equal(byId('chart-heading').textContent, projectedChart.title);
    assert.equal(byId('chart-data-status').textContent, 'Saved chart data. This chart is read-only.');
    assert.deepEqual([...byId('chart-values').rows].map(row => [...row.cells].map(cell => cell.textContent)), [
        ['Category', 'Measured', 'Budget'],
        ['North', '25.5 L', '30.0 L'],
        ['South', '0.0 L', 'No value'],
    ]);
    assert.equal(byId('chart-values').querySelectorAll('th[scope="row"]').length, 2);
    byId('chart-close').click();
    assert.equal(pane.hidden, true);
    assertSameNode(document.activeElement, button);
    byId('present').click();
    assert.equal(canvas.querySelector('.shape-chart svg').outerHTML, graphic.outerHTML);
    assertNoNode(canvas.querySelector('.slide-chart-data, .chart-has-action'));
    assert.deepEqual(requests, [get]);
});

test('Slides moves a chart, replots at the new size and keeps Chart data separate from dragging', async t => {
    function chartRevision(version, x, width) {
        const data = identifiedRevision(version);
        delete data.presenceScope;
        data.deck.slides[0].shapes.push({
            ...shape([]), id: 8, x, width, chart: projectedChart, chartTransform: { canMove: true, canResize: true },
        });
        return data;
    }
    const { byId, key, requests, document } = await openEditor(t, [
        chartRevision('v1', 10, 70), proof(chartRevision('v2', 11, 70)), proof(chartRevision('v3', 11, 80)),
        proof(chartRevision('v4', 11, 70)),
    ]);
    const canvas = byId('canvas'), chart = canvas.querySelector('.shape-chart');
    const button = chart.querySelector('button');
    const plot = chart.querySelector('svg');
    chart.focus();
    key(chart, 'ArrowRight');
    await setImmediate();
    assert.equal(chart.style.left, '11%');
    assertSameNode(chart.querySelector('svg'), plot);
    key(canvas.querySelector('[data-handle="e"]'), 'ArrowRight', { shiftKey: true });
    await setImmediate();
    assert.equal(chart.style.width, '80%');
    assertSameNode(chart.querySelector('button'), button);
    assert.equal(chart.querySelector('svg').getAttribute('viewBox'), '0 0 160 100');
    assert.equal(byId('thumbnails').querySelector('.shape-chart svg').getAttribute('viewBox'), '0 0 160 100');
    byId('undo').click();
    await setImmediate();
    assert.equal(canvas.querySelector('.shape-chart').style.width, '70%');
    const trigger = canvas.querySelector('.slide-chart-data');
    trigger.click();
    assert.equal(byId('chart-pane').hidden, false);
    assertSameNode(document.activeElement, byId('chart-close'));
    assert.ok(canvas.querySelector('.object-frame'));
    assert.equal(byId('editor-tab-chart').hidden, false);
    assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { shape: 8, x: 11 }),
        chained(postEdit('v2', 'transform', 0, { shape: 8, width: 80 })), restore('v3')]);
});

test('Slides displays only the chart handles allowed by PowerPoint frame locks', async t => {
    const data = revision('v1');
    const permissions = [{ canMove: false, canResize: true }, { canMove: true, canResize: false }, null];
    data.deck.slides[0].shapes = permissions.map((chartTransform, index) =>
        ({ ...shape([]), id: 8 + index, chart: projectedChart, chartTransform }));
    const { byId, key, requests } = await openEditor(t, [data]);
    const canvas = byId('canvas');
    const [fixed, movable, locked] = canvas.querySelectorAll('.shape-chart');
    const handles = () => [...canvas.querySelectorAll('[data-handle]')].map(button => button.dataset.handle).sort();
    fixed.click();
    assert.deepEqual(handles(), ['e', 's', 'se']);
    key(fixed, 'ArrowRight');
    key(fixed, 'Delete');
    movable.click();
    assert.deepEqual(handles(), ['move']);
    assert.equal(locked.matches('.selectable'), false);
    assert.ok(locked.querySelector('.slide-chart-data'));
    assert.deepEqual(requests, [get]);
});

test('Slides uses cached series precision for chart data and keeps the axis format', async t => {
    const data = revision('v1');
    data.deck.slides[0].shapes.push({
        ...shape([]), id: 8, width: 90, height: 75,
        chart: {
            kind: 'line', title: 'On-time delivery', format: '0%', minimum: 0.8, maximum: 1, majorUnit: 0.1,
            labels: ['Apr', 'Jul', 'Sep'],
            series: [
                { name: 'Target', values: [0.96, 0.96, 0.96], dataFormat: '0.0%' },
                { name: 'Actual', values: [0.934, 0.898, 0.95], dataFormat: '0.0%' },
            ],
        },
    });
    const { byId } = await openEditor(t, [data]);
    const canvas = byId('canvas');
    assert.deepEqual([...canvas.querySelectorAll('.shape-chart svg text[text-anchor="end"]:not([font-size])')]
        .map(tick => tick.textContent), ['80%', '90%', '100%']);
    canvas.querySelector('.slide-chart-data').click();
    assert.equal(byId('chart-pane').hidden, false);
    assert.deepEqual([...byId('chart-values').tBodies[0].rows].map(row => [...row.cells].map(cell => cell.textContent)), [
        ['Apr', '96.0%', '93.4%'],
        ['Jul', '96.0%', '89.8%'],
        ['Sep', '96.0%', '95.0%'],
    ]);
});


const chartPointPost = (version, expected, value) => postEdit(version, 'chartPoint', 3, {
    shape: 8, chartPoint: { slideId: 259, series: 17, point: 2, expected, value },
});


function submitSeriesStyle(editor) {
    const form = editor.byId('chart-pane').querySelector('form');
    form.dispatchEvent(new editor.document.defaultView.SubmitEvent('submit', {
        cancelable: true, submitter: editor.byId('chart-point-apply'),
    }));
}

function styledChart(version, style = {}) {
    const data = chartPointRevision(version);
    const shape = data.deck.slides[3].shapes[1];
    shape.chartSeriesEdits = { colors: [0, 1], lines: [1] };
    Object.assign(shape.chart.series[1], { color: '#AABBCC', markers: true }, style);
    return data;
}

test('Slides Chart tab follows selection and keeps an edited series bound to its original chart', async t => {
    const data = styledChart('v1');
    data.deck.slides[3].shapes[1].chartTransform = { canMove: true };
    const editor = await openEditor(t, [data]);
    const { byId, document, key, requests } = editor;
    const ribbon = document.defaultView.CellBridgeRibbon;
    assert.equal(ribbon.select('Chart'), false);
    byId('thumbnails').children[3].click();
    const chart = byId('canvas').querySelector('.shape-chart');
    chart.focus();
    assert.equal(ribbon.select('Chart'), true);
    byId('chart-format').click();
    assert.equal(byId('chart-pane').hidden, false);
    assert.equal(byId('chart-format-view').hidden, false);
    assert.equal(byId('chart-data-view').hidden, true);
    byId('chart-series-list').lastElementChild.click();
    byId('chart-series-dashed').click();
    assert.equal(byId('chart-show-data').disabled, true);
    assert.equal(unloadBlocked(editor), true);
    ribbon.select('Home');
    assert.ok(byId('new-slide').disabled);
    assert.ok(byId('insert-image').disabled);
    assert.ok(byId('delete-chart').disabled);
    assert.equal(ribbon.commands.get('new-slide').execute(), false);
    assert.equal(byId('chart-point-apply').disabled, false);
    byId('canvas').click();
    assert.equal(ribbon.select('Chart'), false);
    assert.equal(byId('chart-pane').hidden, false);
    submitSeriesStyle(editor);
    await setImmediate();
    assert.match(byId('chart-point-status').textContent, /original chart/);
    byId('previous').click();
    byId('next').click();
    assert.ok(byId('canvas').querySelector('.shape-chart[data-selected]'));
    assert.ok(byId('chart-series-dashed').checked);
    assert.equal(ribbon.select('Chart'), true);
    key(byId('chart-series-dashed'), 'Escape');
    assert.equal(unloadBlocked(editor), false);
    assert.equal(byId('new-slide').disabled, false);
    byId('chart-show-data').click();
    assert.equal(byId('chart-data-view').hidden, false);
    assert.equal(key(byId('chart-show-data'), 'Home'), true);
    assert.equal(byId('position').value, 'Slide 4 of 4');
    key(byId('chart-show-data'), 'Escape');
    assert.equal(byId('chart-pane').hidden, true);
    assertSameNode(document.activeElement, byId('chart-format'));
    byId('chart-data').click();
    byId('canvas').click();
    assert.equal(byId('chart-pane').hidden, true);
    assert.equal(ribbon.select('Chart'), false);
    assert.deepEqual(requests, [get]);
});

test('Slides styles the rendered series in Chart data and restores its appearance through Undo and Redo', async t => {
    const changes = { color: '#2058AE', dashed: true, markers: false };
    const editor = await openEditor(t, [styledChart('v1'), proof(styledChart('v2', changes)),
        proof(styledChart('v3')), proof(styledChart('v4', changes))]);
    const { byId, document, requests } = editor;
    const value = openPointChart(editor).querySelector('button');
    byId('chart-show-format').click();
    const styles = () => byId('chart-series-list').querySelectorAll('.chart-series-edit');
    styles()[1].click();
    assert.equal(byId('chart-series-name').textContent, 'Actual');
    assertSameNode(document.activeElement, byId('chart-series-color'));
    assert.equal(byId('chart-series-color').value, '#aabbcc');
    assert.equal(byId('chart-series-markers').checked, true);
    assert.equal(value.disabled, true);
    byId('chart-series-color').click();
    byId('editor-color-palette').querySelector('[data-color="#2058ae"]').click();
    byId('chart-series-dashed').click();
    byId('chart-series-markers').click();
    assert.equal(unloadBlocked(editor), true);
    submitSeriesStyle(editor);
    assert.equal(byId('chart-series-markers').disabled, true);
    await setImmediate();
    assert.equal(byId('chart-pane').hidden, false);
    assert.equal(byId('chart-series-editor').hidden, true);
    assertSameNode(document.activeElement, styles()[1]);
    assert.equal(unloadBlocked(editor), false);
    const line = () => byId('canvas').querySelector('svg [stroke="#2058AE"][stroke-dasharray="5 4"]');
    assert.ok(line());
    byId('chart-close').click();
    byId('undo').click();
    await setImmediate();
    assertNoNode(line());
    byId('redo').click();
    await setImmediate();
    assert.ok(line());
    assert.deepEqual(requests, [get, postEdit('v1', 'chartSeries', 3, {
        shape: 8, chartSeries: { slideId: 259, series: 1, ...changes },
    }), restore('v2'), restore('v3')]);
});

test('Slides exposes only permitted series fields and submits only the changed line property', async t => {
    function data(version, dashed) {
        const data = styledChart(version, { dashed });
        const shape = data.deck.slides[3].shapes[1];
        delete shape.chartSeriesIds;
        shape.chartSeriesEdits.colors = [0];
        return data;
    }
    const editor = await openEditor(t, [data('v1', false), proof(data('v2', true))]);
    const { byId, document } = editor;
    openPointChart(editor);
    byId('chart-show-format').click();
    const [target, actual] = byId('chart-series-list').querySelectorAll('.chart-series-edit');
    assert.doesNotMatch(byId('chart-data-status').textContent, /read-only/);
    target.click();
    assert.ok(byId('chart-series-dashed').parentElement.hidden);
    assert.ok(byId('chart-series-markers').disabled);
    editor.input('chart-series-color', '#aaaabb');
    byId('chart-point-cancel').click();
    assertSameNode(document.activeElement, target);
    assert.equal(unloadBlocked(editor), false);
    actual.click();
    assert.ok(byId('chart-series-color').parentElement.hidden);
    assertSameNode(document.activeElement, byId('chart-series-dashed'));
    submitSeriesStyle(editor);
    assertSameNode(document.activeElement, actual);
    actual.click();
    byId('chart-series-dashed').click();
    submitSeriesStyle(editor);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'chartSeries', 3, {
        shape: 8, chartSeries: { slideId: 259, series: 1, dashed: true },
    })]);
});

test('Slides keeps section and chart style commands out of read-only presentations', async t => {
    const data = styledChart('v1');
    data.canEdit = false;
    Object.assign(data.deck.slides[3], { canRenameSection: true, sectionName: 'Review' });
    const editor = await openEditor(t, [data], { status: 'Read-only' });
    const { byId, document } = editor;
    openPointChart(editor);
    assert.equal(byId('chart-modes').hidden, true);
    assertNoNode(byId('chart-series-list').querySelector('.chart-series-edit'));
    byId('chart-close').click();
    const label = byId('thumbnails').querySelector('.thumbnail-section');
    label.dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    assertNoNode(byId('section-name'));
    assert.equal(slideCommands(document).command('rename-section'), undefined);
    assert.deepEqual(editor.requests, [get]);
});

test('Slides recovers updated series controls after a rejected save and allows retry', async t => {
    const editor = await openEditor(t, [styledChart('v1'), Response.json({ error: 'Rejected' }, { status: 400 }),
        proof(styledChart('v2', { markers: false, dashed: true }))]);
    const { byId } = editor;
    openPointChart(editor);
    byId('chart-show-format').click();
    byId('chart-series-list').querySelectorAll('.chart-series-edit')[1].click();
    byId('chart-series-markers').click();
    submitSeriesStyle(editor);
    await setImmediate();
    assert.equal(byId('chart-point-status').textContent, 'Rejected');
    assert.equal(byId('chart-series-markers').checked, false);
    byId('chart-series-dashed').click();
    editor.document.querySelector('.editor-recovery-action button').click();
    const recovery = byId('editor-recovery');
    assert.match(recovery.querySelector('textarea').value, /markers: false[\s\S]*Current chart draft[\s\S]*dashed: true/);
    recovery.close();
    submitSeriesStyle(editor);
    await setImmediate();
    assert.equal(byId('chart-point-status').textContent, 'Style saved.');
    assert.equal(unloadBlocked(editor), false);
});

test('Slides rejects a style saved to the wrong series and recovers the attempted change', async t => {
    const wrong = styledChart('v2');
    wrong.deck.slides[3].shapes[1].chart.series[0].color = '#ABCDEF';
    const editor = await openEditor(t, [styledChart('v1'), wrong]);
    const { byId } = editor;
    openPointChart(editor);
    byId('chart-show-format').click();
    byId('chart-series-list').querySelectorAll('.chart-series-edit')[1].click();
    editor.input('chart-series-color', '#abcdef');
    submitSeriesStyle(editor);
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Reload required');
    assert.ok(byId('chart-series-color').disabled);
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Series 2 · Actual\ncolor: #ABCDEF/);
    assert.match(original.value, /color: #AABBCC/);
});

function chartLabelRevision(version, name = 'Actual', first = 'Apr') {
    const data = chartPointRevision(version);
    const shape = data.deck.slides[3].shapes[1];
    shape.chartSeriesIds = [0, 17];
    shape.chartLabelEdits = { seriesNames: [17], categorySeries: 0, categoryPoints: [0, 2] };
    shape.chart.series[1].name = name;
    shape.chart.labels[0] = first;
    return data;
}

test('Slides saves series and category labels using native series IDs and restores the edited heading', async t => {
    const editor = await openEditor(t, [
        chartLabelRevision('v1'), proof(chartLabelRevision('v2', 'Q3 actual')),
        proof(chartLabelRevision('v3', 'Q3 actual', 'April')), proof(chartLabelRevision('v4', 'Q3 actual')),
        proof(chartLabelRevision('v5', 'Q3 actual', 'April')),
    ]);
    const { byId, document, requests } = editor;
    openPointChart(editor);
    const table = byId('chart-values');
    const series = () => table.tHead.querySelector('.chart-label-edit');
    const category = () => table.tBodies[0].querySelector('.chart-label-edit');
    assert.deepEqual([...table.querySelectorAll('.chart-label-edit')].map(button => button.textContent),
        ['Actual', 'Apr', 'Sep']);
    assertNoNode(table.tHead.rows[0].cells[1].querySelector('button'));
    series().click();
    const field = table.tHead.querySelector('#chart-point-value');
    assertSameNode(document.activeElement, field);
    assert.equal(field.maxLength, 120);
    assert.equal(field.inputMode, 'text');
    assert.equal(field.value, 'Actual');
    assert.equal(byId('chart-point-value').getAttribute('aria-label'), 'Series name');
    editor.input(field.id, 'Q3 actual');
    assert.equal(unloadBlocked(editor), true);
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assertSameNode(document.activeElement, series());
    assert.equal(series().textContent, 'Q3 actual');
    assert.equal(unloadBlocked(editor), false);
    category().click();
    assert.equal(byId('chart-point-value').getAttribute('aria-label'), 'Category label');
    editor.input(field.id, 'April');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assertSameNode(document.activeElement, category());
    assert.equal(category().textContent, 'April');
    assert.equal(byId('chart-point-status').textContent, 'Label saved.');
    table.tBodies[0].rows[0].cells[1].querySelector('button').click();
    assert.equal(field.inputMode, 'decimal');
    assert.equal(field.maxLength, 64);
    assert.equal(byId('chart-point-value').getAttribute('aria-label'), 'Target, April (percent)');
    byId('chart-point-cancel').click();
    byId('chart-close').click();
    byId('undo').click();
    await setImmediate();
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'chartLabel', 3, { shape: 8,
            chartLabel: { slideId: 259, series: 17, expected: 'Actual', text: 'Q3 actual' } }),
        chained(postEdit('v2', 'chartLabel', 3, { shape: 8,
            chartLabel: { slideId: 259, series: 0, point: 0, expected: 'Apr', text: 'April' } })),
        restore('v3'), restore('v4'),
    ]);
    openPointChart(editor);
    assert.equal(category().textContent, 'April');
});

test('Slides tabs through writable chart labels and values in row order, skipping styles and gaps', async t => {
    function data(version, name, first) {
        const data = chartLabelRevision(version, name, first);
        data.deck.slides[3].shapes[1].chartSeriesEdits = { colors: [0, 1] };
        return data;
    }
    const editor = await openEditor(t, [data('v1'), proof(data('v2', 'Actuals')), proof(data('v3', 'Actuals', 'April'))]);
    const { byId, document, key, input, requests } = editor;
    openPointChart(editor);
    const table = byId('chart-values');
    const field = () => table.querySelector('#chart-point-value');
    const tab = (shiftKey = false) => assert.equal(key(field(), 'Tab', { shiftKey }), false);
    const active = (row, column, value) => {
        assertSameNode(document.activeElement, field());
        assertSameNode(field().closest('td, th'), table.rows[row].cells[column]);
        assert.equal(field().value, value);
        assert.deepEqual([field().selectionStart, field().selectionEnd], [0, value.length]);
    };
    table.tHead.querySelector('.chart-label-edit').click();
    active(0, 2, 'Actual');
    input(field().id, 'Actuals');
    tab();
    await setImmediate();
    active(1, 0, 'Apr');
    input(field().id, 'April');
    tab(true);
    await setImmediate();
    active(0, 2, 'Actuals');
    tab(true);
    assertSameNode(document.activeElement, table.parentElement);
    table.rows[1].cells[2].querySelector('button').click();
    tab();
    active(2, 2, '89.8');
    tab(true);
    active(1, 2, '93.4');
    assert.equal(field().getAttribute('aria-label'), 'Actuals, April (percent)');
    tab();
    tab();
    active(3, 0, 'Sep');
    tab();
    active(3, 1, '96');
    tab();
    active(3, 2, '95');
    tab();
    assertSameNode(document.activeElement, byId('chart-close'));
    assert.deepEqual(requests, [get,
        postEdit('v1', 'chartLabel', 3, { shape: 8,
            chartLabel: { slideId: 259, series: 17, expected: 'Actual', text: 'Actuals' } }),
        chained(postEdit('v2', 'chartLabel', 3, { shape: 8,
            chartLabel: { slideId: 259, series: 0, point: 0, expected: 'Apr', text: 'April' } })),
    ]);
});

test('Slides commits a chart blur once and opens the clicked cell only after the save succeeds', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [chartPointRevision('v1'), () => pending.promise]);
    const { byId, document, input, key, requests } = editor;
    const cell = openPointChart(editor);
    const table = byId('chart-values');
    cell.querySelector('button').click();
    const field = cell.querySelector('#chart-point-value');
    assertSameNode(document.activeElement, field);
    assert.equal(byId('chart-point-apply').hidden, false);
    input(field.id, '95.6%');
    const other = table.rows[1].cells[1].querySelector('button');
    other.focus();
    other.click();
    await setImmediate();
    assert.equal(field.readOnly, true);
    assert.equal(field.value, '95.6%');
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.956)]);
    pending.resolve(Response.json(proof(chartPointRevision('v2', 0.956))));
    await setImmediate();
    assert.equal(table.rows[3].cells[2].textContent, '95.6%');
    assertSameNode(document.activeElement, table.rows[1].cells[1].querySelector('input'));
    assert.equal(document.activeElement.value, '96');
    input(field.id, 'invalid');
    key(field, 'Tab');
    table.rows[3].cells[2].querySelector('button').click();
    assertSameNode(field.closest('td'), table.rows[1].cells[1]);
    assert.equal(field.getAttribute('aria-invalid'), 'true');
    assert.equal(field.value, 'invalid');
    assert.equal(unloadBlocked(editor), true);
    key(field, 'Escape');
    assertNoNode(table.querySelector('input'));
    assertSameNode(document.activeElement, table.rows[1].cells[1].querySelector('button'));
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.956)]);
});

test('Slides saves a chart value on blur without taking focus back or saving a canceled edit', async t => {
    const editor = await openEditor(t, [chartPointRevision('v1'), proof(chartPointRevision('v2', 0.956))]);
    const { byId, document, input, requests } = editor;
    openPointChart(editor).querySelector('button').click();
    const table = byId('chart-values');
    input('chart-point-value', '95.6');
    table.parentElement.focus();
    await setImmediate();
    assertSameNode(document.activeElement, table.parentElement);
    assert.equal(table.rows[3].cells[2].textContent, '95.6%');
    table.rows[3].cells[2].querySelector('button').click();
    input('chart-point-value', '99');
    byId('chart-point-cancel').focus();
    byId('chart-point-cancel').click();
    assertNoNode(table.querySelector('input'));
    assert.equal(table.rows[3].cells[2].textContent, '95.6%');
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.956)]);
});

test('Slides waits for composition before committing a localized chart number on blur', async t => {
    function data(version, value) {
        const data = chartPointRevision(version, value);
        data.deck.slides[3].shapes[1].chart.series[1].dataFormat = '0.00" L"';
        return data;
    }
    const editor = await openEditor(t, [data('v1', 0.95), proof(data('v2', 0.96))]);
    const { byId, document, input, key, requests } = editor;
    openPointChart(editor).querySelector('button').click();
    const field = byId('chart-point-value');
    assert.equal(field.value, (0.95).toLocaleString());
    field.dispatchEvent(new document.defaultView.CompositionEvent('compositionstart'));
    input(field.id, (0.96).toLocaleString());
    key(field, 'Enter', { isComposing: true });
    field.blur();
    await setImmediate();
    assert.deepEqual(requests, [get]);
    field.dispatchEvent(new document.defaultView.CompositionEvent('compositionend'));
    await setImmediate();
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.96)]);
    assert.equal(byId('chart-values').rows[3].cells[2].textContent, (0.96).toLocaleString() + ' L');
});

test('Slides switches from an unchanged chart value to another cell or series controls in one click', async t => {
    const editor = await openEditor(t, [styledChart('v1')]);
    const { byId, document, requests } = editor;
    openPointChart(editor).querySelector('button').click();
    const table = byId('chart-values');
    const next = table.rows[1].cells[2];
    next.querySelector('button').click();
    assertSameNode(document.activeElement, next.querySelector('input'));
    assert.equal(document.activeElement.value, '93.4');
    byId('chart-show-format').click();
    byId('chart-series-list').querySelector('.chart-series-edit').click();
    assertSameNode(document.activeElement, byId('chart-series-color'));
    assertNoNode(table.querySelector('input'));
    assert.deepEqual(requests, [get]);
});

test('Slides validates label drafts and keeps the text for recovery if a different category changed', async t => {
    const wrong = chartLabelRevision('v2');
    wrong.deck.slides[3].shapes[1].chart.labels[1] = 'April';
    const editor = await openEditor(t, [chartLabelRevision('v1'), wrong]);
    const { byId, requests } = editor;
    openPointChart(editor);
    const button = byId('chart-values').querySelector('tbody .chart-label-edit');
    button.click();
    for (const invalid of [' ', 'x'.repeat(121), 'a\u2028b']) {
        editor.input('chart-point-value', invalid);
        editor.key(editor.byId('chart-point-value'), 'Enter');
        assert.match(byId('chart-point-status').textContent, /120 characters/);
    }
    byId('chart-point-cancel').click();
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(requests, [get]);
    button.click();
    editor.input('chart-point-value', 'April');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assert.equal(byId('chart-point-value').readOnly, true);
    assert.equal(byId('save-status').textContent, 'Reload required');
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Category Apr .*\nProposed label: April/);
    assert.match(original.value, /Original label: Apr/);
});

test('Slides keeps chart labels read-only without a matching permission and native series', async t => {
    for (const permissions of [null, { seriesNames: [1], categorySeries: 1, categoryPoints: [0] },
        { categoryPoints: [0], seriesNames: [] }]) {
        const data = chartLabelRevision('v1');
        data.deck.slides[3].shapes[1].chartLabelEdits = permissions;
        const editor = await openEditor(t, [data]);
        assert.ok(openPointChart(editor).querySelector('.chart-point-edit'));
        assertNoNode(editor.byId('chart-values').querySelector('th button'));
    }
});

test('Slides saves one percent chart point by native address and reverses the saved point', async t => {
    const editor = await openEditor(t, [
        chartPointRevision('v1'), proof(chartPointRevision('v2', 0.956)), proof(chartPointRevision('v3')),
        proof(chartPointRevision('v4', 0.956)),
    ]);
    const { byId, document, requests } = editor;
    const cell = openPointChart(editor);
    const button = cell.querySelector('button');
    assert.equal(button.getAttribute('aria-label'), 'Edit Actual, Sep, 95.0%');
    button.click();
    assertSameNode(document.activeElement, byId('chart-point-value'));
    assert.equal(byId('chart-point-value').getAttribute('aria-label'), 'Actual, Sep (percent)');
    assert.equal(byId('chart-point-value').value, '95');
    editor.input('chart-point-value', '95.6');
    assert.deepEqual(requests, [get]);
    assert.equal(cell.textContent, '95.0%');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assert.deepEqual(requests, [get, chartPointPost('v1', 0.95, 0.956)]);
    assert.equal(byId('chart-pane').hidden, false);
    assertNoNode(byId('chart-point-value'));
    assert.equal(byId('chart-point-status').textContent, 'Value saved.');
    assert.equal(document.activeElement.textContent, '95.6%');
    byId('chart-close').click();
    byId('undo').click();
    await setImmediate();
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(requests, [
        get, chartPointPost('v1', 0.95, 0.956), restore('v2'), restore('v3'),
    ]);
    assert.equal(openPointChart(editor).textContent, '95.6%');
});

test('Slides preserves extra percent digits and rejects invalid input, no-ops and canceled drafts', async t => {
    const editor = await openEditor(t, [chartPointRevision('v1', 0.950000000000123)]);
    const { byId, document, requests } = editor;
    const button = openPointChart(editor).querySelector('button');
    assert.equal(button.textContent, '95.0000000000123%');
    button.click();
    assert.equal(byId('chart-point-value').value, '95.0000000000123');
    for (const invalid of ['', 'NaN', '1e500', '1e-500', '95.00000000001234', '95.6.1']) {
        editor.input('chart-point-value', invalid);
        editor.key(editor.byId('chart-point-value'), 'Enter');
        assert.match(byId('chart-point-status').textContent, /15 significant digits/);
        assert.equal(byId('chart-point-value').getAttribute('aria-invalid'), 'true');
    }
    editor.input('chart-point-value', '95.0000000000123%');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    assert.equal(byId('chart-point-status').textContent, 'Value unchanged.');
    assertSameNode(document.activeElement, button);
    button.click();
    editor.input('chart-point-value', '98');
    assert.equal(byId('save-status').textContent, 'Draft');
    byId('chart-point-cancel').click();
    assert.equal(byId('save-status').textContent, 'Saved');
    assertSameNode(document.activeElement, button);
    button.click();
    editor.input('chart-point-value', '99');
    assert.equal(editor.key(byId('chart-point-value'), 'Escape'), false);
    assertNoNode(byId('chart-point-value'));
    assert.equal(byId('chart-pane').hidden, false);
    assertSameNode(document.activeElement, button);
    assert.deepEqual(requests, [get]);
});

test('Slides keeps chart data readable without valid edit metadata or edit permissions', async t => {
    for (const ids of [undefined, [17], [17, 17], [4, -1], [4, 17.1], [4, '17'], { 0: 4, 1: 17 }]) {
        await t.test(JSON.stringify(ids) ?? 'missing series IDs', async t => {
            const data = chartPointRevision('v1');
            data.deck.slides[3].shapes[1].chartSeriesIds = ids;
            const editor = await openEditor(t, [data]);
            assert.equal(openPointChart(editor).textContent, '95.0%');
            assertNoNode(editor.byId('chart-values').querySelector('button'));
            assert.equal(editor.byId('chart-values').tBodies[0].rows[1].cells[1].textContent, 'No value');
            assert.deepEqual(editor.requests, [get]);
        });
    }
    const data = chartPointRevision('v1');
    data.canEdit = false;
    const editor = await openEditor(t, [data], { status: 'Read-only' });
    assert.equal(openPointChart(editor).textContent, '95.0%');
    assertNoNode(editor.byId('chart-values').querySelector('button'));
});

test('Slides keeps a failed chart draft open and allows an explicit retry', async t => {
    const editor = await openEditor(t, [
        chartPointRevision('v1'), () => Response.json({ error: 'The value could not be saved.' }, { status: 400 }),
        chartPointRevision('v2', 0.956),
    ]);
    const cell = openPointChart(editor);
    cell.querySelector('button').click();
    editor.input('chart-point-value', '95.6');
    editor.key(editor.byId('chart-point-value'), 'Tab', { shiftKey: true });
    await setImmediate();
    assert.equal(editor.byId('chart-pane').hidden, false);
    assert.equal(editor.byId('chart-point-value').value, '95.6');
    assert.equal(editor.byId('chart-point-status').textContent, 'The value could not be saved.');
    assert.equal(editor.byId('chart-point-value').readOnly, false);
    editor.byId('chart-values').querySelector('.chart-point-edit').click();
    await setImmediate();
    assertSameNode(editor.document.activeElement, cell.querySelector('input'));
    assert.deepEqual(editor.requests, [get, chartPointPost('v1', 0.95, 0.956)]);
    editor.key(editor.byId('chart-point-value'), 'Enter');
    await setImmediate();
    assert.equal(editor.byId('chart-point-status').textContent, 'Value saved.');
    assert.deepEqual(editor.requests, [get, chartPointPost('v1', 0.95, 0.956), chartPointPost('v1', 0.95, 0.956)]);
});

test('Slides drafts warn for unsent chart edits and export newer text after a retryable failure', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [chartPointRevision('v1'), () => pending.promise]);
    const { byId } = editor;
    openPointChart(editor).querySelector('button').click();
    assert.equal(unloadBlocked(editor), false);
    editor.input('chart-point-value', '95.5');
    assert.equal(unloadBlocked(editor), true);
    editor.input('chart-point-value', '95%');
    assert.equal(unloadBlocked(editor), false);
    editor.input('chart-point-value', '95.6');
    editor.key(editor.byId('chart-point-value'), 'Enter');
    assert.equal(byId('chart-point-value').readOnly, true);
    pending.resolve(Response.json({ error: 'The value could not be saved.' }, { status: 400 }));
    await setImmediate();
    assert.equal(byId('chart-point-value').readOnly, false);
    editor.input('chart-point-value', '96');
    editor.document.querySelector('.editor-recovery-action button').focus();
    editor.document.querySelector('.editor-recovery-action button').click();
    const recovery = byId('editor-recovery');
    const [local, original] = recovery.querySelectorAll('textarea');
    assert.match(local.value, /Proposed raw value: 0.956[\s\S]*Current chart draft[\s\S]*Proposed raw value: 0.96/);
    assert.match(original.value, /Original raw value: 0.95/);
    recovery.close();
    byId('chart-point-cancel').click();
    assert.equal(unloadBlocked(editor), false);
    assert.deepEqual(editor.requests, [get, chartPointPost('v1', 0.95, 0.956)]);
});

test('Slides stops chart replay on conflicts and rejects a saved result for another point', async t => {
    const wrong = chartPointRevision('v2');
    wrong.deck.slides[3].shapes[1].chart.series[1].values[1] = 0.956;
    for (const [label, response] of [
        ['version conflict', conflict],
        ['mismatched result', wrong],
        ['uncertain server result', () => Response.json({ error: 'The result is unknown.' }, { status: 500 })],
    ]) {
        await t.test(label, async t => {
            const editor = await openEditor(t, [chartPointRevision('v1'), response]);
            openPointChart(editor).querySelector('button').click();
            editor.input('chart-point-value', '95.6');
            editor.key(editor.byId('chart-point-value'), 'Enter');
            await setImmediate();
            assert.equal(editor.byId('chart-pane').hidden, false);
            assert.equal(editor.byId('chart-point-value').readOnly, true);
            assert.equal(editor.byId('undo').disabled, true);
            assert.equal(editor.byId('save-status').textContent, 'Reload required');
            editor.document.querySelector('.editor-recovery-action button').click();
            const [local, original] = editor.byId('editor-recovery').querySelectorAll('textarea');
            assert.match(local.value, /Slide 4[\s\S]*On-time delivery\nSeries Actual \(ID 17\)\nCategory Sep \(point 3\)\nProposed raw value: 0.956/);
            assert.match(original.value, /Original raw value: 0.95$/);
            editor.key(editor.byId('chart-point-value'), 'Enter');
            await setImmediate();
            assert.deepEqual(editor.requests, [get, chartPointPost('v1', 0.95, 0.956)]);
            editor.byId('editor-recovery').close();
            editor.byId('chart-point-cancel').click();
            editor.byId('chart-close').click();
            editor.document.querySelector('.editor-recovery-action button').click();
            assert.match(local.value, /Proposed raw value: 0.956/);
            assert.match(original.value, /Original raw value: 0.95$/);
        });
    }
});

test('Slides keeps malformed charts out of rendering and object authoring', async t => {
    const data = revision('v1');
    data.deck.width = 80;
    data.deck.slides[0].shapes.push(
        { ...shape([]), id: 8, chart: { ...projectedChart, labels: [null] } },
        { ...shape([]), id: 9, chart: { ...projectedChart, minimum: -Number.MAX_VALUE } },
        { ...shape([]), id: 10, height: 0, chart: projectedChart },
        { ...shape([]), id: 11, x: Number.MAX_VALUE, chart: projectedChart },
        { ...shape([]), id: 12, chart: projectedChart },
    );
    const { byId, requests } = await openEditor(t, [data]);
    const canvas = byId('canvas');
    assert.equal(canvas.querySelectorAll('.shape-chart svg').length, 1);
    assert.equal(canvas.querySelectorAll('.slide-chart-data').length, 1);
    assert.equal(canvas.querySelectorAll('.shape-chart.selectable').length, 0);
    assert.doesNotMatch(canvas.innerHTML, /NaN|Infinity/);
    assert.deepEqual(requests, [get]);
});

test('Slides uses projected preset paths and their paints on the canvas, thumbnails and in presentation', async t => {
    const data = revision('v1');
    const [arrow] = data.deck.slides[0].shapes;
    const path = 'M0 5 L35 5 L35 0 L50 10 L35 20 L35 15 L0 15 Z';
    Object.assign(arrow, { height: 20, drawing: {
        geometry: 'rightArrow', rotation: 90, flipHorizontal: true, stroke: '#123456', strokeWidth: 2, dash: 'dash',
        gradient: { angle: 0, scaled: true, stops: [{ offset: 0, color: '#ffffff' }, { offset: 1, color: '#000000' }] },
        paths: [{ data: path, fill: true, stroke: true }],
    } });
    const [flowchart] = data.deck.slides[1].shapes;
    const frame = 'M0 0 L50 0 L50 50 L0 50 Z';
    const bars = 'M6.25 0 L6.25 50 M43.75 0 L43.75 50';
    Object.assign(flowchart, {
        groupPath: [19], groupMatrix: { a: 0, b: -1, c: 2, d: 0 },
        drawing: { geometry: 'flowChartPredefinedProcess', fill: '#abcdef', stroke: '#123456', strokeWidth: 2,
            paths: [{ data: frame, fill: true, stroke: true }, { data: bars, fill: false, stroke: true }] },
    });
    const { byId, fields, thumbnailObserver } = await openEditor(t, [data], { observeThumbnails: true });
    const canvas = byId('canvas');
    const [first, second] = byId('thumbnails').children;

    function checkArrow(container) {
        const svg = container.querySelector('svg.shape-drawing');
        const outline = svg.querySelector('path');
        assert.equal(svg.getAttribute('viewBox'), '0 0 50 20');
        assert.equal(svg.parentElement.style.transform, 'rotate(90deg) scale(-1, 1)');
        assert.equal(outline.getAttribute('d'), path);
        assert.equal(outline.getAttribute('fill'), `url(#${svg.querySelector('linearGradient').id})`);
        assert.equal(outline.getAttribute('stroke'), '#123456');
        assert.equal(outline.getAttribute('stroke-dasharray'), '8 6');
    }

    function checkFlowchart(container) {
        const svg = container.querySelector('svg.shape-drawing');
        const [outline, dividers] = svg.querySelectorAll('path');
        assert.equal(svg.parentElement.style.transform, 'matrix(0, -1, 2, 0, 0, 0)');
        assert.equal(outline.getAttribute('d'), frame);
        assert.equal(outline.getAttribute('fill'), '#abcdef');
        assert.equal(dividers.getAttribute('d'), bars);
        assert.equal(dividers.getAttribute('fill'), 'none');
        assert.equal(dividers.getAttribute('stroke'), '#123456');
    }

    assert.equal(fields()[0].value, 'Title');
    checkArrow(canvas);
    checkArrow(first);
    thumbnailObserver.show(second, true);
    checkFlowchart(second);
    byId('present').click();
    checkArrow(canvas);
    assert.equal(canvas.querySelector('p').textContent, 'Title');
    second.click();
    checkFlowchart(canvas);
    assert.equal(canvas.querySelector('p').textContent, 'Another slide');
});

test('Slides renders open connectors with arrows, dashes and flips in all slide views', async t => {
    const data = revision('v1');
    const bent = 'M0 0 L12.5 0 L12.5 50 L50 50';
    const curved = 'M0 0 C0 0 0 25 0 50';
    for (const [slide, geometry, width, path] of [
        [0, 'bentConnector3', 50, bent],
        [1, 'curvedConnector2', 0, curved],
    ]) {
        data.deck.slides[slide].shapes.push({
            ...shape([]), id: 20, width,
            drawing: { geometry, rotation: 30, flipHorizontal: true, flipVertical: true,
                fill: '#2468ac', stroke: '#123456', strokeWidth: 2, dash: 'dash', head: 'triangle', tail: 'arrow',
                paths: [{ data: path, fill: false, stroke: true }] },
        });
    }
    const { byId, thumbnailObserver } = await openEditor(t, [data], { observeThumbnails: true });
    const canvas = byId('canvas');
    const [first, second] = byId('thumbnails').children;

    function check(container, data, viewBox) {
        const svg = container.querySelector('svg.shape-drawing');
        const outline = svg.querySelector('svg > path');
        assert.equal(svg.getAttribute('viewBox'), viewBox);
        assert.equal(svg.parentElement.style.transform, 'rotate(30deg) scale(-1, -1)');
        assert.equal(outline.getAttribute('d'), data);
        assert.equal(outline.getAttribute('fill'), 'none');
        assert.equal(outline.getAttribute('stroke'), '#123456');
        assert.equal(outline.getAttribute('stroke-dasharray'), '8 6');
        const [head, tail] = svg.querySelectorAll('marker');
        assert.equal(outline.getAttribute('marker-start'), `url(#${head.id})`);
        assert.equal(outline.getAttribute('marker-end'), `url(#${tail.id})`);
        assert.equal(head.getAttribute('orient'), 'auto-start-reverse');
        assert.equal(tail.getAttribute('orient'), 'auto-start-reverse');
        assert.equal(head.firstElementChild.getAttribute('fill'), '#123456');
        assert.equal(head.firstElementChild.getAttribute('stroke'), 'none');
        assert.equal(tail.getAttribute('overflow'), 'visible');
        assert.equal(tail.firstElementChild.getAttribute('fill'), 'none');
        assert.equal(tail.firstElementChild.getAttribute('stroke'), '#123456');
        return head.id;
    }

    assert.notEqual(check(canvas, bent, '0 0 50 50'), check(first, bent, '0 0 50 50'));
    thumbnailObserver.show(second, true);
    check(second, curved, '0 0 1 50');
    byId('present').click();
    check(canvas, bent, '0 0 50 50');
    second.click();
    check(canvas, curved, '0 0 1 50');
});

test('Slides merges and rebases edits while their thumbnail is offscreen', async t => {
    const remote = revision('v2', ['Title', 'Remote detail', 'Footer', 'Another slide']);
    remote.deck.slides[0].shapes[0].paragraphs[1].format = { italic: true };
    const saved = revision('v3', ['Local title', 'Remote detail', 'Footer', 'Another slide']);
    const savedShape = saved.deck.slides[0].shapes[0];
    savedShape.x = 25;
    savedShape.paragraphs[0].format = { bold: true };
    savedShape.paragraphs[1].format = { italic: true };
    const editor = await openEditor(t, [revision('v1'), conflict, remote, saved], { observeThumbnails: true });
    const { byId, thumbnail, thumbnailObserver: observer } = editor;
    const [first] = byId('thumbnails').children;
    editor.fields()[0].focus();
    byId('bold').click();
    editor.edit(0, 'Local title');
    byId('next').click();
    assert.equal(thumbnail(0), '');

    editor.save();
    await setImmediate();

    const posted = change(0, 'Local title', { bold: true });
    assert.deepEqual(editor.requests, [get, post('v1', posted), get, post('v2', posted)]);
    assert.equal(byId('save-status').textContent, 'Saved');
    assert.deepEqual(editor.values(), ['Another slide']);
    assert.equal(thumbnail(0), '');
    observer.show(first, true);
    assert.equal(thumbnail(0), 'Local titleRemote detailFooter');
    assert.equal(first.querySelector('.shape').style.left, '25%');
    assert.equal(first.querySelectorAll('p')[0].style.fontWeight, '700');
    assert.equal(first.querySelectorAll('p')[1].style.fontStyle, 'italic');
    observer.show(first, false);
    byId('undo').click();
    assert.equal(byId('position').value, 'Slide 1 of 2');
    assert.equal(thumbnail(0), 'TitleRemote detailFooter');
    byId('redo').click();
    assert.equal(thumbnail(0), 'Local titleRemote detailFooter');
});

test('Slides removes thumbnail observations on undo and restores them after page navigation', async t => {
    const source = 'data:image/png;base64,AQ==';
    const replacement = 'data:image/png;base64,Ag==';
    const withPicture = (version, images, image) => {
        const data = identifiedRevision(version, [firstSlide, secondSlide]);
        delete data.presenceScope;
        data.deck.images = images;
        data.deck.slides[1].shapes.push({ ...shape([]), id: 2, drawing: { image } });
        return data;
    };
    const editor = await openEditor(t, [withPicture('v1', [source], 0), withAppendedSlide(withPicture('v2', [source], 0)),
        proof(withPicture('v3', [replacement, source], 1)), withAppendedSlide(withPicture('v4', [replacement], 0))],
    { observeThumbnails: true });
    const { byId, document, thumbnail, thumbnailObserver: observer } = editor;
    const rail = byId('thumbnails');
    editor.menuAction('slide-actions', 'Add slide at end');
    await setImmediate();
    assert.equal(rail.children.length, 3, byId('message').textContent);
    const [first, second] = rail.children;
    observer.show(first, false);
    observer.show(second, true);
    const picture = second.querySelector('img');
    const removed = rail.lastElementChild;
    assert.equal(observer.targets.has(removed), true);
    byId('undo').click();
    await setImmediate();
    assert.equal(observer.targets.has(removed), false, byId('message').textContent);
    assert.equal(removed.isConnected, false);
    observer.show(removed, true);
    assertSameNodes(rail.children, [first, second]);
    assertSameNodeSet(observer.targets, [first, second]);
    assertSameNode(second.querySelector('img'), picture);
    observer.show(second, false);
    observer.show(second, true);
    const remapped = second.querySelector('img');
    assert.equal(remapped.src, source);
    byId('redo').click();
    await setImmediate();
    assertSameNodes(observer.targets, rail.children);
    assertSameNode(rail.children[1], second);
    assertNotSameNode(second.querySelector('img'), remapped);
    assert.equal(second.querySelector('img').src, replacement);
    assert.equal(rail.lastElementChild.querySelectorAll('.shape').length, 2);

    const window = document.defaultView;
    window.dispatchEvent(new window.Event('pagehide'));
    assert.equal(observer.targets.size, 0);
    observer.show(first, true);
    assert.equal(thumbnail(0), '');
    window.dispatchEvent(new window.Event('pageshow'));
    assertSameNodes(observer.targets, rail.children);
    observer.show(first, true);
    assert.equal(thumbnail(0), firstSlide[1]);
});

test('Slides Find counts literal matches across slides and wraps in both directions', async t => {
    const data = revision('v1', ['A.B and a.b', 'AxB', 'Other text', 'Read-only A.B']);
    data.deck.slides[1].shapes[0].paragraphs[0].readOnly = true;
    const editor = await openEditor(t, [data]);
    const { document, byId, key } = editor;
    const find = byId('find-text');
    const result = () => byId('find-result').textContent;
    const highlighted = () => document.querySelector('#canvas [data-find-match]');
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(1, 3, 'backward');

    assert.equal(key(field, 'f', { ctrlKey: true }), false);
    assertSameNode(document.activeElement, find);
    assert.equal(byId('find').getAttribute('aria-expanded'), 'true');
    editor.input('find-text', 'a.b');
    assert.equal(result(), 'Match 1 of 3, slide 1');
    assertSameNode(highlighted(), field.parentElement);
    assert.equal(key(find, 'Enter'), false);
    assert.equal(result(), 'Match 2 of 3, slide 1');
    assert.deepEqual([field.selectionStart, field.selectionEnd, field.selectionDirection], [1, 3, 'backward']);
    byId('find-next').click();
    assert.equal(result(), 'Match 3 of 3, slide 2');
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.equal(highlighted().textContent, 'Read-only A.B');

    key(find, 'Enter');
    assert.equal(result(), 'Match 1 of 3, slide 1');
    key(find, 'Enter', { shiftKey: true });
    assert.equal(result(), 'Match 3 of 3, slide 2');
    byId('find-previous').click();
    assert.equal(result(), 'Match 2 of 3, slide 1');
    assert.equal(key(find, 'ArrowRight'), true);

    editor.input('find-text', '[');
    assert.equal(result(), 'No matches');
    assertNoNode(highlighted());
    assert.equal(byId('find-next').disabled, true);
    assert.equal(byId('find-previous').disabled, true);
    editor.input('find-text', '');
    assert.equal(result(), '');
    assert.equal(key(find, 'Escape'), false);
    assert.equal(byId('find-bar').hidden, true);
    assert.equal(byId('find').getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, byId('canvas'));
    assert.deepEqual(editor.requests, [get]);
    assert.equal(byId('save-status').textContent, 'Saved');
});

test('Slides Find preserves editing, undo, save and presentation shortcuts', async t => {
    const editor = await openEditor(t, [revision('v1'), revision('v2', ['Route map', 'Detail', 'Footer', 'Another slide'])]);
    const { document, byId, key } = editor;
    const find = byId('find-text');
    const result = () => byId('find-result').textContent;
    editor.edit(0, 'Route map');
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(2, 5);
    assert.equal(key(field, 'f', { metaKey: true }), false);
    editor.input('find-text', 'route');
    assert.equal(result(), 'Match 1 of 1, slide 1');
    key(find, 'Escape');
    assertSameNode(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 5]);

    byId('find').click();
    assert.equal(key(find, 'z', { ctrlKey: true }), true);
    assert.equal(key(field, 'z', { ctrlKey: true }), false);
    assert.equal(result(), 'No matches');
    assert.equal(key(field, 'z', { ctrlKey: true, shiftKey: true }), false);
    assert.equal(result(), '1 match');
    key(find, 'Enter');
    assert.equal(result(), 'Match 1 of 1, slide 1');
    find.focus();
    assert.equal(key(find, 's', { ctrlKey: true }), false);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Route map'))]);

    byId('present').click();
    assert.equal(byId('find-bar').hidden, true);
    assertNoNode(document.querySelector('[data-find-match]'));
    assert.equal(key(byId('canvas'), 'f', { ctrlKey: true }), true);
    assert.equal(byId('find-bar').hidden, true);
    assert.equal(key(byId('canvas'), 'ArrowRight'), false);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    assert.equal(key(byId('canvas'), 'Escape'), false);
    assert.equal(document.body.classList.contains('presenting'), false);
});
