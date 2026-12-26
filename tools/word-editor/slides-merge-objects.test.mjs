import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, assertSameNodes, readAsset } from './test-assets.mjs';
import {
    shape, revision, conflict, get, change, post, postEdit, proof, chained, restore, groupedRevision,
    firstSlide, identifiedRevision, openEditor, slideCommands, chartPointRevision, unloadBlocked,
    objectClick, drawingPointer, isMenuItemDisabled, slideMenuItems, assertGroupedArrangeMenu, rightClick,
    firstPosition, secondPosition, multiObjectRevision,
} from './slides-merge.fixture.mjs';

function selectTwoObjects(editor) {
    const [first, second] = editor.byId('canvas').querySelectorAll('.selectable');
    first.click();
    objectClick(second, { shiftKey: true });
    return [first, second];
}

function hyperlinkRevision(version, link, text = 'First slide') {
    const data = multiObjectRevision(version);
    const [object] = data.deck.slides[0].shapes;
    Object.assign(object, { canEditLink: true, link });
    object.paragraphs[0].text = text;
    return data;
}

test('Slides hyperlinks save pending text first, retain the text selection and support undo and removal', async t => {
    const text = 'Draft text';
    const url = 'https://example.org/a%20b?name=me@example.org#details';
    const editor = await openEditor(t, [hyperlinkRevision('v1'), hyperlinkRevision('v2', undefined, text),
        proof(hyperlinkRevision('v3', url, text)), proof(hyperlinkRevision('v4', undefined, text)),
        proof(hyperlinkRevision('v5', url, text)), proof(hyperlinkRevision('v6', undefined, text))]);
    const { byId, document, key, requests } = editor;
    const button = byId('slide-link'), dialog = byId('slide-link-dialog');
    assert.match(slideCommands(document).reason(button), /Select one editable/);
    editor.edit(0, text);
    const field = editor.fields()[0];
    field.focus();
    field.setSelectionRange(1, 5, 'backward');
    assert.ok(slideCommands(document).suggested.includes(button));
    assert.equal(key(field, 'k', { ctrlKey: true }), false);
    assert.ok(dialog.open && dialog.hasAttribute('data-editor-panel'));
    assertSameNode(document.activeElement, byId('slide-link-url'));
    assert.match(dialog.textContent, /whole object/);
    assert.ok(byId('slide-link-actions').hidden);
    key(document.activeElement, 'Escape');
    assertSameNode(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [1, 5]);
    button.click();
    editor.input('slide-link-url', url);
    dialog.querySelector('[value="apply"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', change(0, text)), postEdit('v2', 'setHyperlink', 0, { shape: 1, text: url })]);
    assert.equal(dialog.open, false);
    const restored = editor.fields()[0];
    assertSameNode(document.activeElement, restored);
    assert.deepEqual([restored.value, restored.selectionStart, restored.selectionEnd, restored.selectionDirection],
        [text, 1, 5, 'backward']);
    byId('undo').click();
    await setImmediate();
    assert.equal(button.classList.contains('has-link'), false);
    byId('redo').click();
    await setImmediate();
    assert.ok(button.classList.contains('has-link'));
    button.click();
    assert.equal(byId('slide-link-url').value, url);
    assert.equal(byId('slide-link-actions').hidden, false);
    const open = byId('slide-link-open');
    assert.deepEqual([open.href, open.target, open.rel], [url, '_blank', 'noopener noreferrer']);
    dialog.querySelector('[value="remove"]').click();
    await setImmediate();
    assert.deepEqual(requests.slice(3), [restore('v3'), restore('v4'), chained(postEdit('v5', 'removeHyperlink', 0, { shape: 1 }))]);
    assert.equal(button.classList.contains('has-link'), false);
});

test('Slides hyperlink shortcuts follow the command scheme and respect selection, other inputs and IME', async t => {
    const editor = await openEditor(t, [hyperlinkRevision('v1')]);
    const { byId, key, document } = editor;
    const window = document.defaultView;
    const button = byId('slide-link'), dialog = byId('slide-link-dialog');
    const [first, second] = byId('canvas').querySelectorAll('.selectable');
    const field = editor.fields()[0];
    field.focus();
    for (const target of [byId('font-size'), byId('find-text'), byId('notes-text'), second])
        assert.ok(key(target, 'k', { ctrlKey: true }));
    for (const modifier of ['altKey', 'shiftKey', 'isComposing'])
        assert.ok(key(field, 'k', { ctrlKey: true, [modifier]: true }));
    field.dispatchEvent(new window.Event('compositionstart'));
    assert.ok(key(field, 'k', { metaKey: true }));
    field.dispatchEvent(new window.Event('compositionend'));
    assert.equal(dialog.open, false);
    window.eval(await readAsset('editor-commands.js'));
    const palette = byId('editor-command-panel');
    const search = palette.querySelector('[role="combobox"]');
    field.setSelectionRange(2, 6);
    assert.equal(key(field, 'q', { altKey: true }), false);
    palette.querySelector('[data-scheme="modern"]').click();
    assert.match(button.title, /Ctrl\+Shift\+K/);
    assert.equal(button.getAttribute('aria-keyshortcuts'), 'Control+Shift+k Meta+Shift+k');
    search.value = 'hyperlink';
    search.dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.match(palette.querySelector('[role="option"]').textContent, /Insert or edit hyperlink/);
    key(search, 'Enter');
    assert.ok(dialog.open);
    dialog.close();
    assertSameNode(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 6]);
    first.focus();
    assert.equal(key(first, 'k', { metaKey: true }), false);
    assert.ok(palette.open);
    assert.equal(dialog.open, false);
    key(search, 'Escape');
    assert.equal(key(first, 'K', { metaKey: true, shiftKey: true }), false);
    assert.ok(dialog.open);
    assert.ok(key(document.activeElement, 'K', { metaKey: true, shiftKey: true }));
    dialog.close();
    assertSameNode(document.activeElement, first);
    objectClick(second, { shiftKey: true });
    assert.ok(button.disabled);
    assert.ok(key(first, 'K', { metaKey: true, shiftKey: true }));
    second.click();
    assert.ok(button.disabled);
    assert.deepEqual(editor.requests, [get]);
});

test('Slides hyperlinks reject unsafe targets on entry and only activate saved web links during presentation', async t => {
    const unsafe = ['javascript:alert(1)', 'data:text/html,test', 'mailto:me@example.org', '//example.org', 'https:///example.org',
        'http://user:pass@example.org', 'https://@example.org', 'https://example.org\\@evil.test', 'https://example.org/%xx',
        'https://example.org/a b', 'https://example.org/\u202e', 'https://example.org/' + 'a'.repeat(4096)];
    const url = 'http://example.org/';
    const data = hyperlinkRevision('v1', unsafe[0]);
    const shapes = data.deck.slides[0].shapes;
    Object.assign(shapes[1], { link: url, canEditLink: true });
    unsafe.slice(1).forEach((link, index) => shapes.push({ ...shape([]), id: 20 + index, link }));
    const { byId, document, input, requests } = await openEditor(t, [data]);
    const dialog = byId('slide-link-dialog');
    byId('canvas').querySelector('.shape').click();
    byId('slide-link').click();
    assert.equal(byId('slide-link-open').hasAttribute('href'), false);
    for (const value of unsafe) {
        input('slide-link-url', value);
        dialog.querySelector('[value="apply"]').click();
        assert.match(dialog.querySelector('.dialog-error').textContent, /HTTP or HTTPS/);
    }
    dialog.close();
    assertNoNode(document.querySelector('.shape[href]'));
    byId('present').click();
    const links = document.querySelectorAll('.shape[href]');
    assert.equal(links.length, 1);
    const [link] = links;
    assert.deepEqual([link.tagName, link.href, link.target, link.rel], ['A', url, '_blank', 'noopener noreferrer']);
    byId('exit').click();
    assertNoNode(document.querySelector('.shape[href]'));
    assert.deepEqual(requests, [get]);
});

test('Slides keeps a changed hyperlink bound to its original object and offers recovery on conflict', async t => {
    const editor = await openEditor(t, [hyperlinkRevision('v1', 'https://old.example/'), conflict()]);
    const { byId, requests } = editor;
    const [first, second] = byId('canvas').querySelectorAll('.selectable');
    first.click();
    byId('slide-link').click();
    const dialog = byId('slide-link-dialog');
    const apply = dialog.querySelector('[value="apply"]');
    const text = 'https://new.example/';
    editor.input('slide-link-url', text);
    assert.ok(unloadBlocked(editor));
    assert.ok(byId('slide-link-actions').hidden);
    second.click();
    apply.click();
    assert.match(dialog.querySelector('.dialog-error').textContent, /selection changed/i);
    assert.deepEqual(requests, [get]);
    first.click();
    apply.click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'setHyperlink', 0, { shape: 1, text })]);
    assert.ok(dialog.open && apply.disabled);
    dialog.querySelector('[aria-controls="editor-recovery"]').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.ok(local.value.includes(text));
    assert.ok(original.value.includes('https://old.example/'));
});

test('Slides toggles objects across text, keyboard focus and the slide background', async t => {
    const data = multiObjectRevision('v1');
    const slides = data.deck.slides;
    slides[0].shapes.push({
        ...shape([]), id: 12, groupPath: [11], groupMatrix: { a: 1, b: 0, c: 0, d: 1 },
        groupTransform: { canMove: true, canResize: false },
    }, { ...shape([]), id: 13, chart: {} });
    const editor = await openEditor(t, [data]);
    const { byId, document, key } = editor;
    const canvas = byId('canvas');
    const [first, second, grouped, chart] = canvas.querySelectorAll('.shape');
    const field = first.querySelector('textarea');
    const selected = () => [...canvas.querySelectorAll('[data-selected]')];
    second.click();
    objectClick(field, { ctrlKey: true });
    assertSameNodes(selected(), [first, second]);
    assertSameNode(document.activeElement, first);
    assert.equal(field.readOnly, true);
    assert.match(byId('object-selection-hint').textContent, /Shift\+Space/);
    assert.equal(byId('object-selection-count').textContent, '2 selected');
    assert.equal(byId('align-objects').disabled, false);
    assert.equal(byId('paragraph-tools').hidden, false);
    assert.equal(byId('bold').disabled, true);
    assert.equal(byId('object-actions').disabled, true);
    assert.deepEqual([...canvas.querySelectorAll('.object-handle')].map(button => button.dataset.handle), ['move']);
    objectClick(grouped, { shiftKey: true });
    objectClick(chart, { shiftKey: true });
    assertSameNodes(selected(), [first, second]);
    key(first, 'Delete');
    key(first, 'Enter');
    assert.deepEqual(editor.requests, [get]);

    field.click();
    assertSameNodes(selected(), [first]);
    assert.equal(field.readOnly, false);
    assert.equal(byId('bold').disabled, false);
    second.focus();
    key(second, ' ', { shiftKey: true });
    assertSameNodes(selected(), [first, second]);
    key(second, ' ', { shiftKey: true });
    assertSameNodes(selected(), [first]);
    key(second, ' ', { shiftKey: true });
    byId('align-objects').focus();
    key(byId('align-objects'), 'Escape');
    key(document.activeElement, 'Escape');
    assertSameNodes(selected(), []);
    assert.equal(byId('align-objects').disabled, true);
    assert.equal(byId('object-selection-count').textContent, '');
    selectTwoObjects(editor);
    canvas.click();
    assertSameNodes(selected(), []);
    selectTwoObjects(editor);
    byId('next').click();
    assertSameNodes(selected(), []);
});

test('Slides keeps the single table cell range and includes a movable table by object selection', async t => {
    const data = multiObjectRevision('v1');
    const table = { canEdit: true, columns: [10, 20], rows: [
        { height: 22, cells: [
            { column: 0, rowSpan: 1, colSpan: 1, text: 'First' },
            { column: 1, rowSpan: 1, colSpan: 1, text: 'Second' },
        ] },
    ] };
    data.deck.slides[0].shapes[1].table = table;
    data.deck.slides[0].shapes.push({ ...shape([]), id: 9, table: { ...table, textOnly: true } });
    const editor = await openEditor(t, [data]);
    const { byId, document } = editor;
    const [first, movable, textOnly] = byId('canvas').querySelectorAll('.shape');
    const cells = movable.querySelectorAll('td');
    first.querySelector('textarea').focus();
    assert.equal(byId('bold').disabled, false);
    assert.equal(byId('table-tools-button').disabled, true);
    assert.equal(byId('table-tools').hidden, true);
    cells[0].click();
    assert.equal(byId('bold').disabled, false);
    assert.equal(byId('table-tools-button').disabled, false);
    objectClick(cells[1], { shiftKey: true });
    assert.equal(byId('table-position').textContent, 'Rows 1 to 1, columns 1 to 2');
    objectClick(first, { shiftKey: true });
    assert.equal(byId('bold').disabled, true);
    assert.equal(byId('table-tools-button').disabled, true);
    assert.equal(byId('table-tools').hidden, true);
    objectClick(textOnly, { ctrlKey: true });
    assert.equal(byId('canvas').querySelectorAll('[data-selected]').length, 2);
    cells[1].click();
    assert.equal(byId('table-tools-button').disabled, false);
    assert.equal(editor.openTableTools(), true);
    assert.equal(byId('table-tools').hidden, false);
    assert.equal(byId('table-position').textContent, 'Row 1, column 2');

    // The event's cell is the edit target even if a different cell was active.
    cells[0].dispatchEvent(new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    assertNoNode(byId('cell-dialog'));
    assertSameNode(byId('cell-text').parentElement, cells[0]);
    assert.equal(byId('cell-text').getAttribute('aria-label'), 'Cell text, row 1, column 1');
    assert.equal(byId('cell-text').value, 'First');
    editor.key(byId('cell-text'), 'Escape');
    assertSameNode(document.activeElement, cells[0]);
    cells[1].focus();
    editor.key(cells[1], 'Enter');
    assertSameNode(byId('cell-text').parentElement, cells[1]);
    assert.equal(byId('cell-text').getAttribute('aria-label'), 'Cell text, row 1, column 2');
    assert.equal(byId('cell-text').value, 'Second');
});

test('Slides leaves navigation keys available to toolbar controls and presentation', async t => {
    const editor = await openEditor(t, [multiObjectRevision('v1')]);
    const { byId, key } = editor;
    const canvas = byId('canvas');
    const toolbar = editor.document.querySelector('.editor-toolbar[data-editor="slides"]');
    assertSameNode(byId('table-tools').parentElement, toolbar);
    const [, second] = selectTwoObjects(editor);
    assert.equal(key(byId('duplicate-slide'), 'ArrowRight'), false);
    assertSameNode(editor.document.activeElement, byId('slide-actions'));
    assert.equal(key(byId('slide-actions'), 'End'), false);
    assertSameNode(editor.document.activeElement, byId('find'));
    assert.equal(canvas.getAttribute('aria-label'), 'Slide 1');
    assert.ok(second.hasAttribute('data-selected'));

    byId('present').click();
    assertSameNode(editor.document.activeElement, canvas);
    assert.equal(key(canvas, 'Tab', { shiftKey: true }), false);
    assertSameNode(editor.document.activeElement, byId('exit'));
    key(byId('next'), 'ArrowRight');
    assert.equal(canvas.getAttribute('aria-label'), 'Slide 2');
    key(byId('previous'), 'Escape');
    assert.equal(editor.document.body.classList.contains('presenting'), false);
    assertSameNode(editor.document.activeElement, byId('present'));
});

test('Slides keeps permanent toolbar controls in place and disables inapplicable actions', async t => {
    const withTextBox = revision('v2');
    withTextBox.deck.slides[0].shapes.push({ ...shape(['']), id: 9, textBox: true });
    const withRect = revision('v3');
    withRect.deck.slides[0].shapes.push({ ...shape(['']), id: 9, textBox: true }, { ...shape([]), id: 10 });
    const editor = await openEditor(t, [revision('v1'), withTextBox, withRect]);
    const { byId, document, fields } = editor;

    for (const id of ['bold', 'object-actions', 'align-objects']) {
        assertNoNode(byId(id).closest('[hidden]'));
        assert.equal(byId(id).disabled, true);
    }
    const [field] = fields();
    field.focus();
    field.setSelectionRange(1, 3);
    assert.equal(byId('bold').disabled, false);
    assert.equal(byId('object-actions').disabled, false);
    assert.equal(byId('align-objects').disabled, true);
    assert.equal(byId('table-tools-button').disabled, true);
    assertSameNode(document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [1, 3]);
    assert.equal(byId('position').value, 'Slide 1 of 2');

    byId('insert-text-box').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), postEdit('v1', 'insertShape', 0, { type: 'textBox' }));
    assertSameNode(document.activeElement, fields().at(-1));
    assert.equal(document.activeElement.value, '');

    byId('insert-shape').click();
    const shapeMenu = byId('slide-shape-menu');
    assert.ok(shapeMenu);
    const items = slideMenuItems(document);
    assert.deepEqual([...items.keys()], [
        ...['Text box', 'Rectangle', 'Rounded rectangle', 'Ellipse', 'Triangle', 'Diamond', 'Right arrow',
            'Line', 'Line arrow', 'Double arrow'].flatMap(label => [label, 'Draw ' + label.toLowerCase()]),
        'Customize shape…',
    ]);
    items.get('Rectangle').click();
    await setImmediate();
    assert.equal(byId('shape-dialog').open, false);
    assert.deepEqual(editor.requests.at(-1), postEdit('v2', 'insertShape', 0, { type: 'rect', color: '#F0AF96' }));
    assertSameNode(document.activeElement, byId('canvas').querySelector('.shape[data-selected]'));

    byId('next').click();
    assert.equal(byId('bold').disabled, true);
    assert.equal(byId('object-actions').disabled, true);
    assert.equal(byId('position').value, 'Slide 2 of 2');
});

function drawingRevision(version, bounds) {
    const data = revision(version);
    Object.assign(data.deck, { width: 800, height: 400 });
    if (bounds) data.deck.slides[0].shapes.push({ ...shape(['']), id: 2, ...bounds });
    return data;
}


function lineRevision(version, bounds = {}, style = {}) {
    const data = identifiedRevision(version, [firstSlide]);
    delete data.presenceScope;
    const drawing = { geometry: 'line', rotation: 0, stroke: '#123456', strokeWidth: 2,
        canCopyLine: true, canEditLineStyle: true, canEditLineEndpoints: true, ...style };
    data.deck.slides[0].shapes = [{ ...shape([]), id: 5, x: 10, y: 20, height: 0, ...bounds, drawing }];
    return data;
}

test('Slides inserts a line from the palette and anchors line style to its toolbar trigger', async t => {
    const data = identifiedRevision('v1', [firstSlide]);
    delete data.presenceScope;
    const saved = identifiedRevision('v2', [firstSlide]);
    delete saved.presenceScope;
    saved.deck.slides[0].shapes.push(lineRevision('v2', {}, { stroke: null }).deck.slides[0].shapes[0]);
    const { byId, document, key, requests } = await openEditor(t, [data, proof(saved)]);
    const { command } = slideCommands(document);
    assert.ok(command('insert-line') && command('insert-lineDoubleArrow'));
    command('insert-lineArrow').run();
    await setImmediate();
    document.defaultView.CellBridgeRibbon.select('Shape');
    const trigger = byId('line-style');
    trigger.getBoundingClientRect = () => new document.defaultView.DOMRect(80, 20, 120, 32);
    trigger.click();
    const dialog = byId('line-style-dialog');
    assert.ok(dialog.open && dialog.hasAttribute('data-editor-panel'));
    assert.equal(trigger.getAttribute('aria-expanded'), 'true');
    assert.equal(dialog.style.top, '57px');
    const outline = document.querySelector('[data-command-ref="slidePaint-shapeOutline"]');
    outline.focus();
    assert.equal(dialog.open, false);
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, outline);
    assert.equal(key(outline, 'ArrowDown'), false);
    await setImmediate();
    assert.equal(outline.getAttribute('aria-expanded'), 'true');
    assert.ok(byId('slide-paint-tools').contains(document.activeElement));
    key(document.activeElement, 'Escape');
    assert.ok(document.activeElement.matches('#canvas .shape-line[data-selected]'));
    trigger.focus();
    key(trigger, 'ArrowDown');
    assertSameNode(document.activeElement, dialog.querySelector('[name="width"]'));
    key(document.activeElement, 'Escape');
    assert.equal(dialog.open, false);
    assert.ok(document.activeElement.matches('#canvas .shape-line[data-selected]'));
    trigger.click();
    assert.match(byId('line-color-hint').textContent, /no color/);
    dialog.querySelector('[value="apply"]').click();
    assert.equal(dialog.open, false);
    assert.deepEqual(requests, [get, postEdit('v1', 'insertShape', 0, { type: 'lineArrow' })]);
});

test('Slides styles a flat line from the selection, preserving custom dashes until explicitly replaced', async t => {
    const custom = { customDash: [4, 2], head: 'diamond' };
    const styled = { ...custom, strokeWidth: 0, tail: 'stealth' };
    const preset = { strokeWidth: 3.5, dash: 'lgDashDot', head: 'none', tail: 'oval' };
    const editor = await openEditor(t, [lineRevision('v1', {}, custom), proof(lineRevision('v2', {}, styled)),
        proof(lineRevision('v3', {}, preset)), proof(lineRevision('v4', {}, { ...preset, stroke: '#107349' }))]);
    const { byId, document, key, requests } = editor;
    const canvas = byId('canvas'), dialog = byId('line-style-dialog');
    const line = () => canvas.querySelector('.shape-line');
    const fields = dialog.querySelector('form').elements;
    const apply = dialog.querySelector('[value="apply"]');
    line().getBoundingClientRect = () => new document.defaultView.DOMRect(50, 20, 200, 0);
    line().focus();
    assert.equal(byId('line-style').hidden, false);
    assert.ok(slideCommands(document).suggested.includes(byId('line-style')));
    assert.equal(document.querySelector('[data-slide-paint="shapeFill"]').disabled, true);
    assert.equal(key(line(), 'Enter'), false);
    assert.ok(dialog.open);
    assert.equal(dialog.style.left, '255px');
    assertSameNode(document.activeElement, fields.width);
    assert.equal(fields.dash.value, '');
    assert.equal(fields.head.value, 'diamond');
    assert.equal(fields.tail.value, 'none');
    assert.equal(byId('line-style-sample').querySelector('line').getAttribute('stroke-dasharray'), '8 4');
    for (const invalid of [-1, 1585]) {
        fields.width.value = invalid;
        apply.click();
        assert.equal(dialog.open, true);
        assert.deepEqual(requests, [get]);
    }
    fields.width.value = '0';
    fields.tail.value = 'stealth';
    fields.tail.dispatchEvent(new document.defaultView.Event('input', { bubbles: true }));
    assert.equal(unloadBlocked(editor), true);
    apply.click();
    await setImmediate();
    assert.equal(dialog.open, false);
    assertSameNode(document.activeElement, line());
    assert.equal(line().querySelector('line').getAttribute('stroke-width'), '0');
    assert.ok(line().querySelector('.line-hit'));
    rightClick(line().querySelector('.line-hit'));
    const items = slideMenuItems(document);
    assert.equal(items.has('Shape fill…'), false);
    assert.ok(items.has('Shape outline…'));
    items.get('Line style…').click();
    fields.width.value = '3.5';
    fields.head.value = 'none';
    fields.tail.value = 'oval';
    fields.dash.value = 'lgDashDot';
    apply.click();
    await setImmediate();
    assert.equal(line().querySelector('line').getAttribute('stroke-dasharray'), '28 10.5 3.5 10.5');
    assert.equal(line().querySelectorAll('marker').length, 1);
    document.querySelector('[data-slide-paint="shapeOutline"]').click();
    byId('slide-paint-tools').querySelector('[data-color="#107349"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'lineStyle', 0, { shape: 5, lineStyle: { width: 0, tail: 'stealth' } }),
        chained(postEdit('v2', 'lineStyle', 0, { shape: 5,
            lineStyle: { width: 3.5, head: 'none', tail: 'oval', dash: 'lgDashDot' } })),
        chained(postEdit('v3', 'shapeOutline', 0, { shape: 5, color: '#107349' })),
    ]);
});

test('Slides edits shape outlines without offering arrows or duplicating the color command', async t => {
    const shapeStyle = { geometry: 'rect', canCopyLine: false, canEditLineEndpoints: false };
    const first = lineRevision('v1', { height: 50 }, shapeStyle);
    const saved = lineRevision('v2', { height: 50 }, { ...shapeStyle, strokeWidth: 3, dash: 'dot' });
    const { document, byId, requests } = await openEditor(t, [first, proof(saved)]);
    const box = byId('canvas').querySelector('.shape');
    box.focus();
    assert.match(byId('line-style').textContent, /Outline style/);
    rightClick(box);
    const items = slideMenuItems(document);
    assert.ok(items.has('Shape fill…') && items.has('Shape outline…'));
    assert.equal(document.querySelectorAll('[role=menuitem][aria-label="Shape outline…"]').length, 1);
    items.get('Outline style…').click();
    const dialog = byId('line-style-dialog');
    assert.equal(dialog.open, true);
    assert.equal(byId('line-arrowheads').hidden, true);
    const fields = dialog.querySelector('form').elements;
    fields.width.value = '3';
    fields.dash.value = 'dot';
    dialog.querySelector('[value="apply"]').click();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'lineStyle', 0,
        { shape: 5, lineStyle: { width: 3, dash: 'dot' } })]);
});

test('Slides respects separate line permissions and rejects collapsing the final extent', async t => {
    const data = lineRevision('v1', { width: 0, height: 50 }, { canEditLineStyle: false });
    const copy = lineRevision('v2', { width: 0, height: 50 }, { canEditLineStyle: false });
    copy.deck.slides[0].shapes.push({ ...copy.deck.slides[0].shapes[0], id: 9, x: 22 });
    const { byId, document, key, requests } = await openEditor(t, [data, copy]);
    const line = byId('canvas').querySelector('.shape-line');
    line.focus();
    assert.equal(byId('line-style').hidden, true);
    assert.equal(document.querySelector('[data-slide-paint="shapeOutline"]').disabled, true);
    assert.ok(line.querySelector('.line-hit'));
    document.defaultView.CellBridgeRibbon.commands.get('object-bounds').execute();
    const dialog = byId('object-bounds-dialog');
    dialog.querySelector('[name="height"]').value = '0';
    dialog.querySelector('[value="apply"]').click();
    assert.match(dialog.querySelector('.dialog-error').textContent, /at least one positive/);
    dialog.querySelector('[value="cancel"]').click();
    assert.equal(key(line, 'd', { ctrlKey: true }), false);
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'copyObject', 0, { shape: 5 })]);
    assertSameNode(document.activeElement, byId('canvas').querySelectorAll('.shape-line')[1]);
});

test('Slides moves a horizontal line by its stroke and resizes either dimension through zero', async t => {
    const editor = await openEditor(t, [lineRevision('v1'), proof(lineRevision('v2', { y: 30 })),
        proof(lineRevision('v3', { y: 30, height: 10 })), proof(lineRevision('v4', { y: 30, width: 0, height: 10 })),
        proof(lineRevision('v5', { y: 30, width: 0, height: 11 }))]);
    const { byId, document, requests, key } = editor;
    const canvas = byId('canvas');
    const line = () => canvas.querySelector('.shape-line');
    const end = () => canvas.querySelector('[aria-label="Resize line end"]');
    const { DOMRect, PointerEvent } = document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(0, 0, 200, 200);
    const pointer = (target, type, clientY) => target.dispatchEvent(new PointerEvent(type, {
        pointerId: 2, clientX: 120, clientY, button: 0, bubbles: true, cancelable: true, altKey: true,
    }));
    assert.equal(pointer(line().querySelector('.line-hit'), 'pointerdown', 40), false);
    pointer(canvas, 'pointerup', 60);
    await setImmediate();
    assert.equal(line().style.top, '30%');
    assert.equal(canvas.querySelectorAll('.object-handle').length, 3);
    pointer(end(), 'pointerdown', 60);
    pointer(canvas, 'pointermove', 80);
    assert.equal(line().querySelector('line').getAttribute('y2'), '10');
    pointer(canvas, 'pointerup', 80);
    await setImmediate();
    document.defaultView.CellBridgeRibbon.commands.get('object-bounds').execute();
    const dialog = byId('object-bounds-dialog');
    dialog.querySelector('[name="width"]').value = '0';
    dialog.querySelector('[value="apply"]').click();
    await setImmediate();
    assert.equal(line().querySelector('.line-hit').getAttribute('x2'), '0');
    assertNoNode(byId('thumbnails').querySelector('.line-hit'));
    key(end(), 'ArrowDown');
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'transform', 0, { shape: 5, y: 30 }),
        chained(postEdit('v2', 'lineEndpoint', 0, { shape: 5, lineEndpoint: { end: 'end', x: 60, y: 40 } })),
        chained(postEdit('v3', 'transform', 0, { shape: 5, width: 0 })),
        chained(postEdit('v4', 'lineEndpoint', 0, { shape: 5, lineEndpoint: { end: 'end', x: 10, y: 41 } })),
    ]);
});

test('Slides resizes a constrained line along its original axis with pointer and keyboard handles', async t => {
    const initial = { x: 30, y: 20, width: 20 };
    const dragged = { x: 27.5, y: 17.5, width: 25 };
    const nudged = { x: 27, y: 18, width: 26 };
    const drawing = { rotation: 90, flipHorizontal: true, canEditLineEndpoints: false, canResizeLineAlongAxis: true };
    const { byId, document, key, requests } = await openEditor(t, [lineRevision('v1', initial, drawing),
        proof(lineRevision('v2', dragged, drawing)), proof(lineRevision('v3', nudged, drawing))]);
    const canvas = byId('canvas');
    const { DOMRect, PointerEvent } = document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(0, 0, 100, 100);
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 5, button: 0, bubbles: true, cancelable: true,
    }));
    const line = () => canvas.querySelector('.shape-line');
    const handle = end => canvas.querySelector(`[data-handle="line-${end}"]`);
    line().focus();
    assertNoNode(canvas.querySelector('[data-handle="rotate"]'));
    assert.equal(handle('start').style.left, '100%');
    assert.equal(handle('end').style.left, '0%');

    pointer(handle('end'), 'pointerdown', 40, 10);
    pointer(canvas, 'pointerup', 65, 35);
    assert.deepEqual(requests, [get]);

    pointer(handle('end'), 'pointerdown', 40, 10);
    pointer(canvas, 'pointermove', 65, 5);
    assert.equal(line().querySelector('line').getAttribute('x2'), '25');
    assert.equal(line().querySelector('line').getAttribute('y2'), '0');
    pointer(canvas, 'pointerup', 65, 5);
    await setImmediate();
    key(handle('start'), 'ArrowDown');
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'transform', 0, { shape: 5, ...dragged }),
        chained(postEdit('v2', 'transform', 0, { shape: 5, ...nudged }))]);
});

test('Slides endpoint handles cross both axes at zoom and preserve arrow identity through undo and redo', async t => {
    const initial = { x: 30, y: 35, width: 30, height: 10 };
    const placed = { x: 62.5, y: 42.5, width: 0, height: 25 };
    const drawing = { rotation: 90, flipHorizontal: true, head: 'triangle', tail: 'oval' };
    const edited = { ...drawing, flipVertical: true };
    const { byId, document, requests } = await openEditor(t, [lineRevision('v1', initial, drawing),
        proof(lineRevision('v2', placed, edited)), proof(lineRevision('v3', initial, drawing)),
        proof(lineRevision('v4', placed, edited))]);
    const canvas = byId('canvas');
    const { DOMRect, PointerEvent } = document.defaultView;
    canvas.getBoundingClientRect = () => new DOMRect(80, 40, 350, 240);
    const pointer = (target, type, x, y) => target.dispatchEvent(new PointerEvent(type, {
        pointerId: 7, clientX: 80 + x * 3.5, clientY: 40 + y * 2.4, button: 0, bubbles: true, cancelable: true,
    }));
    const line = () => canvas.querySelector('.shape-line');
    const handle = end => canvas.querySelector(`[data-handle="line-${end}"]`);
    const point = end => {
        const { style } = canvas.querySelector('.object-frame');
        const w = parseFloat(style.width), h = parseFloat(style.height);
        const { left, top } = handle(end).style;
        const x = w * (parseFloat(left) / 100 - .5), y = h * (parseFloat(top) / 100 - .5);
        assert.equal(style.transform, 'rotate(90deg)');
        return [parseFloat(style.left) + w / 2 - y, parseFloat(style.top) + h / 2 + x];
    };
    function checkPoint(end, x, y) {
        const actual = point(end);
        assert.ok(Math.hypot(actual[0] - x, actual[1] - y) < 1 / 12700, `${end}: ${actual} vs ${[x, y]}`);
    }

    line().focus();
    const shaft = line().querySelector('line');
    const markers = [shaft.getAttribute('marker-start'), shaft.getAttribute('marker-end')];
    assert.ok(markers.every(Boolean) && markers[0] !== markers[1]);
    checkPoint('start', 50, 55);
    checkPoint('end', 40, 25);
    // Keep the grab offset even when the pointer starts off the handle center.
    pointer(handle('end'), 'pointerdown', 41, 26);
    for (const [x, y] of [[50, 30], [75, 30], [75, 55], [75, 80], [50, 80], [25, 80], [25, 55], [25, 30], [50, 30]]) {
        pointer(canvas, 'pointermove', x + 1, y + 1);
        checkPoint('start', 50, 55);
        checkPoint('end', x, y);
        assert.deepEqual([shaft.getAttribute('marker-start'), shaft.getAttribute('marker-end')], markers);
    }
    pointer(canvas, 'pointerup', 76, 56);
    await setImmediate();
    assertSameNode(document.activeElement, handle('end'));
    checkPoint('start', 50, 55);
    checkPoint('end', 75, 55);
    byId('undo').click();
    await setImmediate();
    checkPoint('end', 40, 25);
    byId('redo').click();
    await setImmediate();
    checkPoint('end', 75, 55);

    pointer(handle('start'), 'pointerdown', 50, 55);
    pointer(canvas, 'pointermove', 120, -5);
    checkPoint('start', 100, 0);
    checkPoint('end', 75, 55);
    pointer(canvas, 'pointercancel', 120, -5);
    checkPoint('start', 50, 55);
    pointer(handle('start'), 'pointerdown', 50, 55);
    pointer(canvas, 'pointermove', 40, 35);
    pointer(canvas, 'pointerup', 75, 55);
    checkPoint('start', 50, 55);
    assert.deepEqual(requests, [get,
        postEdit('v1', 'lineEndpoint', 0, { shape: 5, lineEndpoint: { end: 'end', x: 75, y: 55 } }),
        restore('v2'), restore('v3'),
    ]);
});

test('Slides recovers the proposed line endpoint after a rejected save', async t => {
    const { byId, document, key, requests } = await openEditor(t, [lineRevision('v1'), conflict]);
    const canvas = byId('canvas');
    canvas.querySelector('.shape-line').focus();
    key(canvas.querySelector('[data-handle="line-end"]'), 'ArrowDown');
    await setImmediate();
    assert.deepEqual(requests, [get,
        postEdit('v1', 'lineEndpoint', 0, { shape: 5, lineEndpoint: { end: 'end', x: 60, y: 21 } })]);
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Proposed end: x 60 pt, y 21 pt/);
    assert.match(original.value, /x 10 pt, y 20 pt, width 50 pt, height 0 pt/);
});

for (const [label, type, dx, dy, lineFlip] of [
    ['Line', 'line', 0, 150],
    ['Line arrow', 'lineArrow', -200, 0, 'horizontal'],
    ['Double arrow', 'lineDoubleArrow', 0, -150, 'vertical'],
    ['Line', 'line', -200, -150, 'both'],
    ['Line arrow', 'lineArrow', -200, -150, 'both'],
    ['Double arrow', 'lineDoubleArrow', -200, -150, 'both'],
    ['Double arrow', 'lineDoubleArrow', -.5, -150, 'both'],
]) {
    test(`Slides draws ${type} with the pointer direction (${dx}, ${dy})`, async t => {
        const width = Math.abs(dx), height = Math.abs(dy);
        const bounds = { x: 300 + Math.min(dx, 0), y: 200 + Math.min(dy, 0), width, height };
        const editor = await openEditor(t, [drawingRevision('v1'), proof(drawingRevision('v2', bounds))]);
        const pointer = drawingPointer(editor);
        editor.menuAction('insert-shape', 'Draw ' + label.toLowerCase());
        assert.match(editor.byId('draw-hint').textContent, /Click to place or drag from start to end/);
        pointer('pointerdown', 500, 420);
        pointer('pointermove', 500 + dx * 2, 420 + dy * 2);
        const preview = editor.byId('canvas').querySelector('.draw-preview');
        assert.equal(preview.getAttribute('viewBox'), `0 0 ${Math.max(1, width)} ${Math.max(1, height)}`);
        const shaft = preview.querySelector('line');
        assert.deepEqual(['x1', 'y1', 'x2', 'y2'].map(key => Number(shaft.getAttribute(key))),
            [dx < 0 ? width : 0, dy < 0 ? height : 0, dx < 0 ? 0 : width, dy < 0 ? 0 : height]);
        assert.equal(shaft.hasAttribute('marker-start'), type === 'lineDoubleArrow');
        assert.equal(shaft.hasAttribute('marker-end'), type !== 'line');
        pointer('pointerup', 500 + dx * 2, 420 + dy * 2);
        await setImmediate();
        assert.deepEqual(editor.requests, [get, postEdit('v1', 'insertShape', 0, { type, ...bounds, ...(lineFlip && { lineFlip }) })]);
    });
}

test('Slides recovers a rejected reverse line draw with origin and direction', async t => {
    const editor = await openEditor(t, [drawingRevision('v1'), conflict]);
    const pointer = drawingPointer(editor);
    editor.menuAction('insert-shape', 'Draw line arrow');
    pointer('pointerdown', 500, 420);
    pointer('pointerup', 100, 120);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'insertShape', 0, {
        type: 'lineArrow', x: 100, y: 50, width: 200, height: 150, lineFlip: 'both',
    })]);
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local] = editor.byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /type: lineArrow\nOrigin: x 100 pt, y 50 pt\nProposed start: x 300 pt, y 200 pt\nProposed end: x 100 pt, y 50 pt\nlineFlip: both/);
});

test('Slides places a default line arrow when Draw line arrow is clicked on the slide', async t => {
    const bounds = { x: 300, y: 200, width: 144, height: 36 };
    const editor = await openEditor(t, [drawingRevision('v1'), proof(drawingRevision('v2', bounds))]);
    const pointer = drawingPointer(editor);
    editor.menuAction('insert-shape', 'Draw line arrow');
    pointer('pointerdown', 500, 420);
    pointer('pointerup', 499, 419);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'insertShape', 0, { type: 'lineArrow', ...bounds })]);
});

test('Slides places a default text box inside the slide edge, focuses it and undoes the insertion', async t => {
    const bounds = { x: 560, y: 340, width: 240, height: 60 };
    const editor = await openEditor(t, [drawingRevision('v1'), proof(drawingRevision('v2', bounds)), proof(drawingRevision('v3'))]);
    const { byId, document, key, requests } = editor;
    const pointer = drawingPointer(editor);
    const button = byId('insert-shape');
    button.focus();
    key(button, 'ArrowDown');
    assert.equal(button.getAttribute('aria-expanded'), 'true');
    const items = slideMenuItems(document);
    assert.equal(byId('slide-shape-menu').querySelectorAll('svg.slide-shape-preview').length, 10);
    assertSameNode(document.activeElement, items.get('Text box'));
    key(document.activeElement, 'ArrowRight');
    assertSameNode(document.activeElement, items.get('Draw text box'));
    key(document.activeElement, 'ArrowDown');
    assertSameNode(document.activeElement, items.get('Draw rectangle'));
    key(document.activeElement, 'ArrowUp');
    assertSameNode(document.activeElement, items.get('Draw text box'));
    key(document.activeElement, 'Enter');
    assert.equal(button.getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, byId('canvas'));
    assert.match(byId('draw-hint').textContent, /Text box.*Click.*drag.*Esc/);
    assert.equal(pointer('pointerdown', 1460, 802), false);
    pointer('pointerup', 1459, 803);
    assert.equal(button.disabled, true);
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'insertShape', 0, { type: 'textBox', ...bounds })]);
    assertSameNode(document.activeElement, editor.fields().at(-1));
    assert.equal(document.activeElement.value, '');
    assert.equal(byId('canvas').classList.contains('drawing'), false);
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v2'));
});

test('Slides previews a shape in every direction and commits the released bounds at canvas zoom', async t => {
    const bounds = { x: 80, y: 40, width: 320, height: 160 };
    const editor = await openEditor(t, [drawingRevision('v1'), proof(drawingRevision('v2', bounds))]);
    const { byId, document, requests } = editor;
    const canvas = byId('canvas');
    const pointer = drawingPointer(editor);
    editor.menuAction('insert-shape', 'Draw right arrow');
    pointer('pointerdown', 700, 420, 1, editor.fields()[0]);
    const preview = canvas.querySelector('.draw-preview');
    assert.equal(preview.style.width, '18%');
    assert.equal(preview.style.height, '24%');
    for (const [x, y, left, top] of [[1340, 740, 50, 50], [60, 740, 10, 50], [1340, 100, 50, 10], [60, 100, 10, 10]]) {
        pointer('pointermove', x, y);
        assert.deepEqual([preview.style.left, preview.style.top, preview.style.width, preview.style.height],
            [left + '%', top + '%', '40%', '40%']);
        assert.ok(preview.querySelector('polygon'));
    }
    pointer('pointermove', 1700, -50);
    assert.equal(preview.style.width, '50%');
    assert.equal(preview.style.top, '0%');
    pointer('pointerup', 60, 100, 2);
    assert.equal(preview.isConnected, true);
    assert.deepEqual(requests, [get]);
    pointer('pointerup', 60, 100);
    pointer('lostpointercapture', 60, 100);
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'insertShape', 0, { type: 'arrow', color: '#F0AF96', ...bounds })]);
    assert.equal(preview.isConnected, false);
    assertSameNode(document.activeElement, canvas.querySelector('.shape[data-selected]'));
});

test('Slides discards drawing on Escape, capture loss, blur or navigation and keeps direct insertion available', async t => {
    const editor = await openEditor(t, [drawingRevision('v1'), drawingRevision('v2', { x: 36, y: 36 })]);
    const { byId, document, requests } = editor;
    const canvas = byId('canvas');
    const pointer = drawingPointer(editor);
    for (const end of ['Escape', 'pointercancel', 'lostpointercapture', 'blur', 'next']) {
        editor.menuAction('insert-shape', 'Draw ellipse');
        pointer('pointerdown', 250, 100);
        pointer('pointermove', 310, 250);
        assert.ok(canvas.querySelector('.draw-preview ellipse'));
        if (end === 'Escape') editor.key(canvas, 'Escape');
        else if (end === 'blur') document.defaultView.dispatchEvent(new document.defaultView.Event('blur'));
        else if (end === 'next') byId('next').click();
        else pointer(end, 310, 250);
        assertNoNode(canvas.querySelector('.draw-preview'));
        assert.equal(canvas.classList.contains('drawing'), false);
        pointer('pointerup', 310, 250);
    }
    byId('previous').click();
    editor.menuAction('insert-shape', 'Draw text box');
    editor.menuAction('insert-shape', 'Diamond');
    await setImmediate();
    assert.equal(byId('draw-hint').textContent, '');
    assert.deepEqual(requests, [get, postEdit('v1', 'insertShape', 0, { type: 'diamond', color: '#F0AF96' })]);
});

test('Slides cancels a drawing before a peer refresh and blocks placement on a read-only revision', async t => {
    const peer = Promise.withResolvers();
    const editor = await openEditor(t, [identifiedRevision('v1'), () => peer.promise], { collaboration: true });
    const pointer = drawingPointer(editor);
    editor.menuAction('insert-shape', 'Draw rounded rectangle');
    pointer('pointerdown', 120, 100);
    assert.ok(editor.document.querySelector('.draw-preview'));
    await editor.advance(5000, 'v2');
    editor.byId('insert-shape').click();
    const items = slideMenuItems(editor.document);
    assert.equal(isMenuItemDisabled(items.get('Draw rounded rectangle')), true);
    assert.equal(isMenuItemDisabled(items.get('Rounded rectangle')), false);
    editor.key(editor.document.activeElement, 'Escape');
    assertNoNode(editor.document.querySelector('.draw-preview'));
    pointer('pointerup', 250, 200);
    peer.resolve(Response.json({ ...identifiedRevision('v2'), canEdit: false }));
    await setImmediate();
    assert.equal(editor.byId('save-status').textContent, 'Read-only');
    assert.equal(editor.menuAction('insert-shape', 'Draw text box'), false);
    assert.deepEqual(editor.requests, [get, get]);
});

for (const [direction, middle] of [
    ['horizontally', { ...secondPosition, x: 40 }],
    ['vertically', { ...secondPosition, y: 41 }],
]) test(`Slides distributes unequal objects ${direction} in one undoable move`, async t => {
    const last = { shape: 9, x: 80, y: 70 };
    function three(version, position) {
        const data = multiObjectRevision(version, firstPosition, position);
        data.deck.slides[0].shapes.push({ ...shape([]), id: 9, x: last.x, y: last.y, width: 10, height: 22 });
        return data;
    }
    const editor = await openEditor(t, [three('v1'), proof(three('v2', middle)), proof(three('v3'))]);
    selectTwoObjects(editor);
    editor.byId('align-objects').click();
    const label = 'Distribute ' + direction;
    assert.ok(isMenuItemDisabled(slideMenuItems(editor.document).get(label)));
    editor.key(editor.document.activeElement, 'Escape');
    const canvas = editor.byId('canvas');
    objectClick(canvas.querySelectorAll('.selectable')[2], { shiftKey: true });
    editor.menuAction('align-objects', label);
    await setImmediate();
    assert.equal(canvas.querySelectorAll('[data-selected]').length, 3);
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'moveObjects', 0, {
        positions: [firstPosition, middle, last],
    }), restore('v2')]);
});

test('Slides theme menu saves once and marks the active palette after the deck refreshes', async t => {
    const palette = { id: 'ocean', name: 'Ocean', colors: ['#155C9E', '#178385', '#9E5815', '#245017', '#311544', '#4A159E'] };
    function deck(version, colors) {
        const data = identifiedRevision(version);
        delete data.presenceScope;
        data.deck.themePalettes = [palette];
        for (const slide of data.deck.slides) slide.themeColors = colors;
        return data;
    }
    const editor = await openEditor(t, [deck('v1', []), proof(deck('v2', palette.colors))]);
    editor.menuAction('theme-colors', 'Ocean');
    await setImmediate();
    editor.byId('theme-colors').click();
    const selected = slideMenuItems(editor.document).get('Ocean');
    assert.equal(selected.getAttribute('aria-current'), 'true');
    selected.click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'themeColors', 0, { slideId: 256, type: 'ocean' })]);
});

test('Slides offers chart deletion only when the server can safely remove the associated parts', async t => {
    function deck(version, deletable) {
        const data = chartPointRevision(version);
        data.deck.slides = [data.deck.slides[3]];
        data.deck.slides[0].shapes[1].canDeleteChart = deletable;
        if (!deletable) data.deck.slides[0].shapes[1].chartTransform = { canMove: true };
        return data;
    }
    const after = deck('v2', false);
    after.deck.slides[0].shapes.pop();
    for (const deletable of [false, true]) {
        const editor = await openEditor(t, [deck('v1', deletable), proof(after)]);
        editor.byId('canvas').querySelector('.shape-chart.selectable').click();
        editor.byId('object-actions').click();
        const actions = slideMenuItems(editor.document);
        assert.ok(actions.has('Chart data'));
        assert.equal(actions.has('Delete chart'), deletable);
        if (deletable) actions.get('Delete chart').click();
        else editor.key(editor.document.activeElement, 'Escape');
        await setImmediate();
        assert.deepEqual(editor.requests, deletable ? [get, postEdit('v1', 'deleteObject', 0, { shape: 8 })] : [get]);
    }
});

for (const [direction, coordinates] of [
    ['left', [10, 20, 10, 36]], ['center', [32.5, 20, 27.5, 36]], ['right', [55, 20, 45, 36]],
    ['top', [10, 20, 45, 20]], ['middle', [10, 32, 45, 28]], ['bottom', [10, 44, 45, 36]],
]) test(`Slides aligns objects at the selection's ${direction}`, async t => {
    const [x1, y1, x2, y2] = coordinates;
    const positions = [{ shape: 1, x: x1, y: y1 }, { shape: 8, x: x2, y: y2 }];
    const editor = await openEditor(t, [multiObjectRevision('v1'), proof(multiObjectRevision('v2', ...positions))]);
    selectTwoObjects(editor);
    editor.menuAction('align-objects', `Align ${direction}`);
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'moveObjects', 0, { positions })]);
    assert.equal(editor.byId('canvas').querySelectorAll('[data-selected]').length, 2);
    assert.equal(editor.byId('undo').disabled, false);
    editor.menuAction('align-objects', `Align ${direction}`);
    assert.equal(editor.requests.length, 2);
});

test('Slides previews a compound drag and replays acknowledged moves with one request each', async t => {
    const dragged = [{ shape: 1, x: 20, y: 25 }, { shape: 8, x: 55, y: 41 }];
    const acknowledged = [{ ...dragged[0], x: 20.00001 }, dragged[1]];
    const nudged = acknowledged.map(position => ({ ...position, y: position.y + 10 }));
    const editor = await openEditor(t, [multiObjectRevision('v1'), proof(multiObjectRevision('v2', ...acknowledged)),
        proof(multiObjectRevision('v3', ...nudged)), proof(multiObjectRevision('v4', ...acknowledged)),
        proof(multiObjectRevision('v5', ...nudged))]);
    const { byId, key } = editor;
    const canvas = byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const [first, second] = selectTwoObjects(editor);
    const { PointerEvent } = canvas.ownerDocument.defaultView;
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, altKey: true, bubbles: true, cancelable: true,
    }));
    pointer(first.querySelector('textarea'), 'pointerdown', 20, 40);
    pointer(canvas, 'pointermove', 40, 50);
    assert.equal(first.style.left, '20%');
    assert.equal(Math.round(parseFloat(second.style.left)), 55);
    assert.deepEqual(editor.requests, [get]);
    pointer(canvas, 'pointerup', 40, 50);
    await setImmediate();
    const handle = canvas.querySelector('.object-handle');
    key(handle, 'ArrowDown', { shiftKey: true });
    await setImmediate();
    byId('undo').click();
    await setImmediate();
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [
        get, postEdit('v1', 'moveObjects', 0, { positions: dragged }), chained(postEdit('v2', 'moveObjects', 0, { positions: nudged })),
        restore('v3'), restore('v4'),
    ]);
    assert.equal(canvas.querySelectorAll('[data-selected]').length, 2);
    assert.equal(byId('redo').disabled, true);
});

test('Slides keeps every original and requested position after rejecting a compound move', async t => {
    const pending = Promise.withResolvers();
    const editor = await openEditor(t, [multiObjectRevision('v1'), () => pending.promise]);
    const [first, second] = selectTwoObjects(editor);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 400, height: 400 });
    const { PointerEvent } = editor.document.defaultView;
    const pointer = (target, type, clientX) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY: 20, pointerId: 1, button: 0, altKey: true, bubbles: true, cancelable: true,
    }));
    pointer(second, 'pointerdown', 20);
    pointer(canvas, 'pointerup', 24);
    await setImmediate();
    assert.equal(first.style.left, '11%');
    assert.equal(second.style.left, '46%');
    pending.resolve(conflict());
    await setImmediate();
    assert.equal(first.style.left, '10%');
    assert.equal(second.style.left, '45%');
    assert.equal(editor.byId('align-objects').disabled, true);
    assert.equal(editor.byId('undo').disabled, true);
    editor.key(second, 'ArrowRight');
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'moveObjects', 0, {
        positions: [{ shape: 1, x: 11, y: 20 }, { shape: 8, x: 46, y: 36 }],
    })]);
    editor.document.querySelector('.editor-recovery-action button').click();
    const [local, original] = editor.byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Object 1 \(ID 1\)\nx 11 pt, y 20 pt\nObject 2 \(ID 8\)\nx 46 pt, y 36 pt/);
    assert.match(original.value, /Object 1 \(ID 1\)\nx 10 pt, y 20 pt\nObject 2 \(ID 8\)\nx 45 pt, y 36 pt/);
});

test('Slides saves pending text before a compound move and blocks other commands until it finishes', async t => {
    const saved = multiObjectRevision('v2');
    const positions = [{ shape: 1, x: 11, y: 20 }, { shape: 8, x: 46, y: 36 }];
    const moved = multiObjectRevision('v3', ...positions);
    const undone = multiObjectRevision('v4');
    for (const data of [saved, moved, undone]) data.deck.slides[0].shapes[0].paragraphs[0].text = 'Local title';
    const { promise, resolve } = Promise.withResolvers();
    const editor = await openEditor(t, [multiObjectRevision('v1'), saved, () => promise, proof(undone)]);
    editor.edit(0, 'Local title');
    const [, second] = selectTwoObjects(editor);
    editor.key(second, 'ArrowRight');
    await setImmediate();
    assert.equal(editor.byId('align-objects').disabled, true);
    assert.equal(editor.menuAction('align-objects', 'Align left'), false);
    editor.key(second, 'ArrowUp');
    resolve(Response.json(proof(moved)));
    await setImmediate();
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Local title')),
        postEdit('v2', 'moveObjects', 0, { positions }),
        restore('v3')]);
    assert.deepEqual(editor.values(), ['Local title']);
    editor.byId('undo').click();
    assert.deepEqual(editor.values(), ['First slide']);
});

test('Slides reports a compound acknowledgement with an unexpected position', async t => {
    const wrong = multiObjectRevision('v2', { ...firstPosition, x: 11 });
    const editor = await openEditor(t, [multiObjectRevision('v1'), wrong]);
    const [, second] = selectTwoObjects(editor);
    editor.key(second, 'ArrowRight');
    await setImmediate();
    assert.match(editor.byId('message').textContent, /did not match the requested object positions/);
    assert.equal(editor.byId('align-objects').disabled, true);
    assert.equal(editor.byId('undo').disabled, true);
});

for (const [mismatch, changeTarget] of [
    ['positions', shape => { shape.x = 45.1; }],
    ['identities', shape => { shape.id = 4; }],
]) test(`Slides stops compound replay when the saved ${mismatch} do not match`, async t => {
    const positions = [{ shape: 1, x: 11, y: 20 }, { shape: 8, x: 46, y: 36 }];
    const wrong = multiObjectRevision('v3');
    changeTarget(wrong.deck.slides[0].shapes[1]);
    const editor = await openEditor(t, [multiObjectRevision('v1'), proof(multiObjectRevision('v2', ...positions)), wrong]);
    const [, second] = selectTwoObjects(editor);
    editor.key(second, 'ArrowRight');
    await setImmediate();
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'moveObjects', 0, { positions }),
        restore('v2')]);
    assert.match(editor.byId('message').textContent, /saved result did not match/);
    assert.equal(editor.byId('redo').disabled, true);
    assert.equal(editor.byId('align-objects').disabled, true);
});

test('Slides moves and resizes a nested object in the displayed coordinate system', async t => {
    const data = groupedRevision('v1');
    const grouped = data.deck.slides[0].shapes[0];
    Object.assign(grouped, { x: 70, y: 10, groupTransform: { canMove: true, canResize: true } });
    const moved = groupedRevision('v2');
    Object.assign(moved.deck.slides[0].shapes[0], grouped, { x: 80, y: 20 });
    const resized = groupedRevision('v3');
    Object.assign(resized.deck.slides[0].shapes[0], grouped, { x: 80, y: 30, width: 45 });
    const restored = { ...moved, version: 'v4', csrfToken: 'token-v4' };
    const resizedAgain = { ...resized, version: 'v5', csrfToken: 'token-v5' };
    for (const revision of [data, moved, resized]) revision.deck.slides[0].slideId = 256;
    const editor = await openEditor(t, [data, proof(moved), proof(resized), proof(restored), proof(resizedAgain)]);
    const canvas = editor.byId('canvas');
    canvas.getBoundingClientRect = () => ({ width: 200, height: 200 });
    const { PointerEvent } = editor.document.defaultView;
    const pointer = (target, type, clientX, clientY) => target.dispatchEvent(new PointerEvent(type, {
        clientX, clientY, pointerId: 1, button: 0, bubbles: true, cancelable: true,
    }));

    pointer(canvas.querySelector('.grouped'), 'pointerdown', 80, 70);
    const frame = canvas.querySelector('.object-frame');
    assert.equal(frame.style.transform, 'matrix(0, 2, -1, 0, 0, 0)');
    assert.equal(frame.style.transformOrigin, '0 0');
    assert.equal(editor.byId('object-actions').disabled, false);
    editor.byId('object-actions').click();
    assertGroupedArrangeMenu(editor.document);
    editor.key(editor.document.activeElement, 'Escape');
    pointer(canvas, 'pointerup', 100, 90);
    await setImmediate();
    pointer(canvas.querySelector('[data-handle="w"]'), 'pointerdown', 80, 70);
    pointer(canvas, 'pointerup', 80, 90);
    await setImmediate();

    assert.deepEqual(editor.requests, [get, postEdit('v1', 'transform', 0, { shape: 12, x: 80, y: 20 }),
        chained(postEdit('v2', 'transform', 0, { shape: 12, width: 45, y: 30 }))]);
    assert.equal(editor.document.activeElement.dataset.handle, 'w');
    editor.key(editor.document.activeElement, 'Delete');
    assert.equal(editor.requests.length, 3);

    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v3'));
    editor.byId('redo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v4'));
});

test('Slides keeps keyboard object controls available while editing a text area', async t => {
    const editor = await openEditor(t, [revision('v1')]);
    const canvas = editor.byId('canvas');
    const [field] = editor.fields();
    field.focus();
    field.setSelectionRange(2, 4);
    canvas.click();
    assertNoNode(canvas.querySelector('.object-frame'));
    assertSameNode(editor.document.activeElement, field);

    field.click();
    const frame = canvas.querySelector('.object-frame');
    assert.ok(frame.querySelector('[aria-label="Move selected object"]'));
    assert.equal(frame.dataset.moveEdge, 's');
    assertSameNode(editor.document.activeElement, field);
    assert.deepEqual([field.selectionStart, field.selectionEnd], [2, 4]);
    assert.equal(editor.byId('bold').disabled, false);

    const window = editor.document.defaultView;
    field.dispatchEvent(new window.PointerEvent('pointerdown', { bubbles: true }));
    canvas.dispatchEvent(new window.MouseEvent('click', { bubbles: true, detail: 1 }));
    assert.ok(canvas.querySelector('.object-frame'));
    canvas.dispatchEvent(new window.PointerEvent('pointerdown', { bubbles: true }));
    canvas.dispatchEvent(new window.MouseEvent('click', { bubbles: true, detail: 1 }));
    assertNoNode(canvas.querySelector('.object-frame'));

    field.click();
    editor.key(field, 'Escape');
    assertSameNode(editor.document.activeElement, canvas);
    assert.ok(canvas.querySelector('.object-frame'));
    const resize = canvas.querySelector('[aria-label="Resize bottom right"]');
    resize.focus();
    assertSameNode(editor.document.activeElement, resize);
    editor.key(resize, 'Escape');
    assertNoNode(canvas.querySelector('.object-frame'));
});
