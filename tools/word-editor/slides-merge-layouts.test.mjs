import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, assertSameNodes, assertSameNodeSet, readAsset } from './test-assets.mjs';
import {
    shape, conflict, get, change, post, postEdit, proof, chained, restore, firstSlide, secondSlide,
    thirdSlide, identifiedRevision, placeholderShape, withAppendedSlide, openEditor, assertThumbnailLabel,
    slideCommands, unloadBlocked, isMenuItemDisabled, openSlideMenu, slideMenuItems, rightClick,
} from './slides-merge.fixture.mjs';

test('Slides inserts after the current slide, moves to the final index and preserves the slide on a delete conflict', async t => {
    const inserted = [259, 'Inserted slide'];
    const editor = await openEditor(t, [identifiedRevision('v1'),
        identifiedRevision('v2', [firstSlide, inserted, secondSlide, thirdSlide]),
        identifiedRevision('v3', [firstSlide, secondSlide, inserted, thirdSlide]), conflict],
    { collaboration: true, observeThumbnails: true });
    const rail = editor.byId('thumbnails');
    const [first, second, third] = rail.children;
    editor.thumbnailObserver.show(second, true);
    const firstPreview = first.querySelector('.shape');
    const secondPreview = second.querySelector('.shape');

    editor.byId('new-slide').click();
    await setImmediate();
    const added = rail.children[1];
    assertSameNodes(rail.children, [first, added, second, third]);
    assert.equal(editor.thumbnailObserver.targets.size, rail.children.length);
    assert.ok([...rail.children].every(node => editor.thumbnailObserver.targets.has(node)));
    assertSameNode(first.querySelector('.shape'), firstPreview);
    assertSameNode(second.querySelector('.shape'), secondPreview);
    assert.equal(editor.thumbnail(1), inserted[1]);
    assertNoNode(third.querySelector('.shape'));
    [...rail.children].forEach((button, i) => assertThumbnailLabel(button, i + 1));
    assert.deepEqual(editor.values(), ['Inserted slide']);
    assertSameNode(editor.document.activeElement, editor.fields()[0]);
    editor.menuAction('slide-actions', 'Move slide later');
    await setImmediate();
    assertSameNodes(rail.children, [first, second, added, third]);
    assert.equal(editor.byId('position').value, 'Slide 3 of 4');
    editor.menuAction('slide-actions', 'Delete slide');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideInsert', 0), postEdit('v2', 'slideMove', 1, { target: 2 }),
        postEdit('v3', 'slideDelete', 2)]);
    assert.deepEqual(editor.values(), ['Inserted slide']);
    assert.equal(editor.byId('save-status').textContent, 'Reload required');
    assert.equal(editor.byId('slide-actions').disabled, true);
    assert.equal(editor.menuAction('slide-actions', 'Delete slide'), false);
});

const slideLayouts = [
    ['title', 'Title slide', ['Title', 'Subtitle']],
    ['titleContent', 'Title and content', ['Title', 'Content']],
    ['section', 'Section header', ['Title', 'Subtitle']],
    ['twoContent', 'Two content', ['Title', 'Content', 'Content']],
    ['comparison', 'Comparison', ['Title', 'Heading', 'Content', 'Heading', 'Content']],
    ['titleOnly', 'Title only', ['Title']],
    ['blank', 'Blank', []],
    ['contentCaption', 'Content with caption', ['Title', 'Caption', 'Content']],
];

const thumbnailActions = ['New slide', 'Duplicate slide', 'Delete slide', 'Move slide earlier', 'Move slide later'];


test('Slides can insert and undo the first slide in an empty presentation', async t => {
    const empty = version => identifiedRevision(version, []);
    const editor = await openEditor(t, [empty('v1'), withAppendedSlide(empty('v2')), proof(empty('v3')), withAppendedSlide(empty('v4'))],
        { collaboration: true });
    const { byId, document, requests } = editor;
    byId('new-slide').click();
    await setImmediate();
    assert.equal(byId('position').value, 'Slide 1 of 1');
    assertSameNode(document.activeElement, editor.fields()[0]);
    byId('undo').click();
    await setImmediate();
    assert.equal(byId('position').value, 'No slides');
    byId('redo').click();
    await setImmediate();
    assert.equal(byId('position').value, 'Slide 1 of 1');
    assert.deepEqual(requests, [get, postEdit('v1', 'slideInsert', 0), restore('v2'), restore('v3')]);
});

for (const command of ['New slide', 'Ctrl+M', 'Add slide at end']) {
    test(`Slides keeps Undo and Redo for ${command} after autosaving the new title`, async t => {
        const original = version => identifiedRevision(version);
        const inserted = version => withAppendedSlide(original(version));
        const title = 'Added title';
        const edited = withAppendedSlide(original('v3'), [placeholderShape(-1, 4, title), placeholderShape(-2)]);
        const cleared = version => withAppendedSlide(original(version), [placeholderShape(-1, 4), placeholderShape(-2)]);
        const editor = await openEditor(t, [original('v1'), inserted('v2'), edited, cleared('v4'), proof(original('v5')),
            cleared('v6')], { collaboration: true });
        const { byId, document, requests } = editor;
        const append = command === 'Add slide at end';
        byId('next').click();
        if (append) editor.menuAction('slide-actions', command);
        else {
            byId('next').click();
            if (command === 'New slide') byId('new-slide').click();
            else assert.equal(editor.key(editor.fields()[0], 'm', { ctrlKey: true }), false);
        }
        await setImmediate();
        assert.equal(openSlideMenu(document), undefined);
        assert.equal(byId('position').value, 'Slide 4 of 4');
        assert.deepEqual(editor.values(), ['', '']);
        assertSameNode(document.activeElement, editor.fields()[0]);
        assert.equal(byId('undo').disabled, false);
        editor.edit(0, title);
        await editor.advance(1500);
        assert.equal(byId('save-status').textContent, 'Autosaved');
        byId('undo').click();
        assert.equal(editor.values()[0], '');
        byId('undo').click();
        await setImmediate();
        assert.equal(byId('position').value, append ? 'Slide 2 of 3' : 'Slide 3 of 3');
        byId('redo').click();
        await setImmediate();
        assert.equal(byId('position').value, 'Slide 4 of 4');
        byId('redo').click();
        assert.equal(editor.values()[0], title);
        assert.deepEqual(requests, [get, postEdit('v1', 'slideInsert', 2),
            chained(post('v2', { slide: 3, shape: -1, paragraph: 0, text: title })),
            chained(post('v3', { slide: 3, shape: 4, paragraph: 0, text: '' })),
            restore('v4', 'v2'), restore('v5')]);
    });
}

test('Slides appends after an in-flight save and keeps earlier text Undo', async t => {
    const pending = Promise.withResolvers();
    const saved = version => identifiedRevision(version, [firstSlide, [257, 'Edited']]);
    const editor = await openEditor(t, [identifiedRevision('v1', [firstSlide, secondSlide]), () => pending.promise,
        withAppendedSlide(saved('v3')), proof(saved('v4'))], { collaboration: true });
    const { byId, requests } = editor;
    byId('next').click();
    editor.edit(0, 'Edited');
    await editor.advance(1500);
    byId('new-slide').click();
    await setImmediate();
    assert.deepEqual(requests, [get, post('v1', { slide: 1, shape: 1, paragraph: 0, text: 'Edited' })]);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    pending.resolve(Response.json(proof(saved('v2'))));
    await setImmediate();
    assert.deepEqual(requests.at(-1), chained(postEdit('v2', 'slideInsert', 1)));
    assert.equal(byId('position').value, 'Slide 3 of 3');
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v3'));
    byId('undo').click();
    assert.deepEqual(editor.values(), [secondSlide[1]]);
});

test('Slides changes the chosen slide in place and preserves its content through Undo and Redo', async t => {
    const revision = (version, changed = false) => {
        const data = identifiedRevision(version, [firstSlide, secondSlide]);
        const target = data.deck.slides[1];
        target.canChangeLayout = true;
        if (changed) target.shapes.push({ ...shape(['']), id: 2, placeholder: 'Content' });
        return data;
    };
    const editor = await openEditor(t, [revision('v1'), proof(revision('v2', true)), proof(revision('v3')),
        proof(revision('v4', true))], { collaboration: true });
    const { byId, document, requests } = editor;
    const button = byId('change-slide-layout');
    assert.equal(button.disabled, true);
    rightClick(byId('thumbnails').children[1]);
    assert.equal(button.disabled, false);
    slideMenuItems(document).get('Change slide layout').click();
    assert.equal(byId('slide-layout-gallery').getAttribute('aria-label'), 'Change slide layout');
    slideMenuItems(document).get('Title and content').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), postEdit('v1', 'slideLayout', 1, { type: 'titleContent' }));
    assert.deepEqual(editor.values(), [secondSlide[1], '']);
    assert.equal(byId('position').value, 'Slide 2 of 2');
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v2'));
    assert.deepEqual(editor.values(), [secondSlide[1]]);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(requests.at(-1), restore('v3'));
    assert.deepEqual(editor.values(), [secondSlide[1], '']);
    button.focus();
    editor.key(button, 'ArrowDown');
    assert.equal(button.getAttribute('aria-expanded'), 'true');
    editor.key(document.activeElement, 'Escape');
    assert.equal(button.getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, button);
});

for (const [type, name, labels] of slideLayouts) {
    test(`Slides inserts the explicit ${name} layout at the end`, async t => {
        const inserted = identifiedRevision('v2', [firstSlide, secondSlide]);
        const layout = inserted.deck.slides[1];
        layout.shapes = labels.map((placeholder, index) => ({
            ...shape(['']), id: index + 2, placeholder,
            x: labels.indexOf(placeholder) === index ? 5 : 50, y: index * 15, width: 40, height: 12,
        }));
        const revisions = [identifiedRevision('v1', [firstSlide]), inserted];
        if (type === 'comparison') {
            const edited = structuredClone(inserted);
            edited.version = 'v3';
            edited.csrfToken = 'token-v3';
            edited.deck.slides[1].shapes[2].paragraphs[0].text = 'Actual revenue';
            edited.deck.slides[1].shapes[4].paragraphs[0].text = 'Budgeted revenue';
            revisions.push(edited);
        }
        const editor = await openEditor(t, revisions, { collaboration: true });
        const button = editor.byId('new-slide-layout');
        button.focus();
        button.click();
        slideMenuItems(editor.document).get(name).click();
        await setImmediate();
        assert.equal(openSlideMenu(editor.document), undefined);
        assert.equal(editor.byId('position').value, 'Slide 2 of 2');
        const requests = [get, postEdit('v1', 'slideInsert', 0, { type })];
        assert.deepEqual(editor.requests, requests);
        assert.deepEqual(editor.values(), labels.map(() => ''));
        const fields = editor.fields();
        const fieldLabels = labels.map((label, index) => labels.indexOf(label) === labels.lastIndexOf(label) ? label :
            `${labels.indexOf(label) === index ? 'Left' : 'Right'} ${label.toLowerCase()}`);
        assert.deepEqual(fields.map(field => field.getAttribute('aria-label')), fieldLabels);
        assert.ok(fields.every(field => field.placeholder));
        assertSameNode(editor.document.activeElement, fields[0] ?? editor.byId('canvas'));
        if (type === 'comparison') {
            editor.edit(2, 'Actual revenue');
            editor.edit(4, 'Budgeted revenue');
            editor.save();
            await setImmediate();
            assert.deepEqual(editor.requests, [...requests, post('v2',
                { slide: 1, shape: 4, paragraph: 0, text: 'Actual revenue' },
                { slide: 1, shape: 6, paragraph: 0, text: 'Budgeted revenue' })]);
            assert.deepEqual(editor.values(), ['', '', 'Actual revenue', '', 'Budgeted revenue']);
        }
    });
}

test('Slides aligns the gallery with New slide and returns focus to its arrow on Escape', async t => {
    const editor = await openEditor(t, [identifiedRevision('v1')], { collaboration: true });
    const button = editor.byId('new-slide-layout');
    button.parentElement.getBoundingClientRect = () => ({ left: 24, top: 56, bottom: 88 });
    button.getBoundingClientRect = () => ({ left: 120, top: 56, bottom: 88 });
    button.focus();
    for (const guard of ['altKey', 'ctrlKey', 'metaKey', 'shiftKey', 'isComposing', 'repeat']) {
        assert.equal(editor.key(button, 'ArrowDown', { [guard]: true }), true, guard);
        assert.equal(openSlideMenu(editor.document), undefined, guard);
    }
    button.addEventListener('keydown', event => event.preventDefault(), { once: true, capture: true });
    assert.equal(editor.key(button, 'ArrowDown'), false);
    assert.equal(openSlideMenu(editor.document), undefined);
    assert.equal(editor.key(button, 'ArrowDown'), false);
    const focused = editor.document.activeElement;
    const items = slideMenuItems(editor.document);
    assert.deepEqual([...items.keys()].sort(), slideLayouts.map(([, label]) => label).sort());
    assertSameNode(focused, items.get('Title slide'));
    assert.equal(openSlideMenu(editor.document).style.left, '24px');
    editor.key(focused, 'Escape');
    assert.equal(openSlideMenu(editor.document), undefined);
    assertSameNode(editor.document.activeElement, button);
    assert.deepEqual(editor.requests, [get]);
});

test('Slides duplicates the selected slide from the toolbar', async t => {
    const copy = [259, secondSlide[1]];
    const snapshot = (version, duplicate) => {
        const data = identifiedRevision(version, [firstSlide, secondSlide, ...(duplicate ? [copy] : []), thirdSlide]);
        data.deck.slides.at(-1).sectionName = duplicate ? 'Summary' : 'Review';
        return data;
    };
    const editor = await openEditor(t, [snapshot('v1'), proof(snapshot('v2', true)), proof(snapshot('v3')), proof(snapshot('v4', true))],
    { collaboration: true, observeThumbnails: true });
    const rail = editor.byId('thumbnails');
    const [first, second, third] = rail.children;
    const button = editor.byId('duplicate-slide');
    assert.equal(button.getAttribute('aria-label'), 'Duplicate slide');
    assert.equal(button.title, 'Duplicate this slide.');

    editor.thumbnailObserver.show(first, true);
    second.click();
    const firstPreview = first.querySelector('.shape');
    const sourcePreview = second.querySelector('.shape');
    button.click();
    assert.equal(button.disabled, true);
    button.click();
    await setImmediate();
    assert.equal(button.disabled, false);
    assert.equal(openSlideMenu(editor.document), undefined);
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideDuplicate', 1)]);
    assert.equal(editor.byId('position').value, 'Slide 3 of 4');
    const duplicate = rail.children[2];
    assertSameNodes(rail.children, [first, second, duplicate, third]);
    assert.equal(editor.thumbnailObserver.targets.size, rail.children.length);
    assert.ok([...rail.children].every(node => editor.thumbnailObserver.targets.has(node)));
    assertSameNode(first.querySelector('.shape'), firstPreview);
    assertSameNode(second.querySelector('.shape'), sourcePreview);
    assert.equal(editor.thumbnail(2), secondSlide[1]);
    assertNoNode(third.querySelector('.shape'));
    third.click();
    assert.deepEqual(editor.values(), [thirdSlide[1]]);
    editor.byId('undo').click();
    await setImmediate();
    assertSameNodes(rail.children, [first, second, third]);
    assertThumbnailLabel(third, 3, 'Review');
    second.click();
    third.click();
    assert.deepEqual(editor.values(), [thirdSlide[1]]);
    assert.equal(editor.byId('position').value, 'Slide 3 of 3');
    editor.byId('redo').click();
    await setImmediate();
    assertSameNode(rail.children[3], third);
    assertThumbnailLabel(third, 4, 'Summary');
    first.click();
    third.click();
    assert.deepEqual(editor.values(), [thirdSlide[1]]);
    assert.equal(editor.byId('position').value, 'Slide 4 of 4');
});

test('Slides right-click selects the thumbnail and saves dirty text before duplicating its slide', async t => {
    const localFirst = [firstSlide[0], 'Draft on the first slide'];
    const copy = [259, secondSlide[1]];
    const editor = await openEditor(t, [identifiedRevision('v1'),
        identifiedRevision('v2', [localFirst, secondSlide, thirdSlide]),
        identifiedRevision('v3', [localFirst, secondSlide, copy, thirdSlide])], { collaboration: true });
    const rail = editor.byId('thumbnails');
    const target = rail.children[1];
    editor.edit(0, localFirst[1]);
    assert.equal(rightClick(target.querySelector('.slide')), false);
    assertSameNode(rail.querySelector('[aria-current]'), target);
    assert.deepEqual(editor.values(), [secondSlide[1]]);
    const items = slideMenuItems(editor.document);
    assert.deepEqual([...items.keys()], ['New slide', 'New slide with layout', 'Change slide layout', 'Duplicate slide',
        'Move slide earlier', 'Move slide later', 'Delete slide', 'Paste object', 'Slide background…', 'Present from here']);
    const menuItems = editor.byId('slide-context-menu').querySelectorAll('[role="menuitem"]');
    assert.equal(menuItems.length, items.size);
    for (const item of menuItems) {
        assert.ok(item.querySelector('.editor-menu-icon[aria-hidden="true"] > svg[viewBox="0 0 24 24"]'));
    }
    assert.ok(items.get('Delete slide').classList.contains('editor-menu-destructive'));
    assert.deepEqual(editor.requests, [get]);
    items.get('Duplicate slide').click();
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, localFirst[1])), postEdit('v2', 'slideDuplicate', 1)]);
    assert.equal(editor.byId('position').value, 'Slide 3 of 4');
    assertSameNode(editor.document.activeElement, rail.children[2]);
    rail.firstElementChild.click();
    assert.deepEqual(editor.values(), [localFirst[1]]);
});

test('Slides opens the focused thumbnail menu by keyboard and restores focus on Escape', async t => {
    const editor = await openEditor(t, [identifiedRevision('v1')], { collaboration: true });
    const target = editor.byId('thumbnails').lastElementChild;
    for (const [key, modifiers] of [['F10', { shiftKey: true }], ['ContextMenu', {}]]) {
        target.focus();
        assert.equal(editor.key(target, key, modifiers), false);
        assert.equal(target.getAttribute('aria-current'), 'true');
        const focused = editor.document.activeElement;
        assert.ok(openSlideMenu(editor.document)?.contains(focused));
        editor.key(focused, 'Escape');
        assert.equal(openSlideMenu(editor.document), undefined);
        assertSameNode(editor.document.activeElement, target);
    }
    assert.deepEqual(editor.requests, [get]);
});

for (const modifier of ['ctrlKey', 'metaKey']) {
    test(`Slides duplicates a focused thumbnail with ${modifier === 'ctrlKey' ? 'Ctrl' : 'Cmd'}+D`, async t => {
        const copy = [259, thirdSlide[1]];
        const editor = await openEditor(t, [identifiedRevision('v1'),
            identifiedRevision('v2', [firstSlide, secondSlide, thirdSlide, copy])], { collaboration: true });
        const target = editor.byId('thumbnails').lastElementChild;
        target.focus();
        assert.equal(editor.key(target, 'd', { [modifier]: true }), false);
        await setImmediate();
        assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideDuplicate', 2)]);
        assert.equal(editor.byId('position').value, 'Slide 4 of 4');
        assertSameNode(editor.document.activeElement, editor.byId('thumbnails').lastElementChild);
    });
}

for (const [name, slides, index, enabled, disabled] of [
    ['at the first slide', [firstSlide, secondSlide], 0, 'Move slide later', ['Move slide earlier']],
    ['at the last slide', [firstSlide, secondSlide], 1, 'Move slide earlier', ['Move slide later']],
    ['with one slide', [firstSlide], 0, 'Duplicate slide', ['Delete slide', 'Move slide earlier', 'Move slide later']],
    ['at the slide limit', Array.from({ length: 256 }, (_, index) => [256 + index, String(index)]),
        1, 'Delete slide', ['New slide', 'Duplicate slide']],
]) {
    test(`Slides guards thumbnail commands ${name}`, async t => {
        const editor = await openEditor(t, [identifiedRevision('v1', slides)], {
            collaboration: true,
            confirm: () => assert.fail('Unexpected deletion prompt'),
        });
        const target = editor.byId('thumbnails').children[index];
        rightClick(target);
        const items = slideMenuItems(editor.document);
        assert.equal(isMenuItemDisabled(items.get(enabled)), false);
        const duplicate = editor.byId('duplicate-slide');
        assert.equal(duplicate.disabled, disabled.includes('Duplicate slide'));
        for (const label of disabled) {
            const item = items.get(label);
            assert.equal(isMenuItemDisabled(item), true, label);
            item.click();
        }
        if (disabled.includes('Duplicate slide')) {
            duplicate.click();
            editor.key(editor.document.activeElement, 'Escape');
            editor.key(target, 'd', { ctrlKey: true });
        }
        await setImmediate();
        assert.deepEqual(editor.requests, [get]);
    });
}

for (const lock of ['canEdit', 'readOnly', 'slideManagementReadOnly']) {
    test(`Slides blocks thumbnail and layout commands when ${lock} disables slide authoring`, async t => {
        const initial = identifiedRevision('v1');
        if (lock === 'canEdit') initial.canEdit = false;
        else initial.deck[lock] = true;
        const editor = await openEditor(t, [initial], {
            collaboration: true,
            status: lock === 'slideManagementReadOnly' ? 'Saved' : 'Read-only',
            confirm: () => assert.fail('Unexpected deletion prompt'),
        });
        assert.equal(editor.byId('new-slide').disabled, true);
        const duplicate = editor.byId('duplicate-slide');
        assert.equal(duplicate.disabled, true);
        duplicate.click();
        const gallery = editor.byId('new-slide-layout');
        assert.equal(gallery.disabled, true);
        gallery.click();
        assert.equal(openSlideMenu(editor.document), undefined);

        const target = editor.byId('thumbnails').children[1];
        target.focus();
        rightClick(target);
        editor.key(target, 'F10', { shiftKey: true });
        editor.key(target, 'ContextMenu');
        if (openSlideMenu(editor.document)) {
            const items = slideMenuItems(editor.document);
            for (const label of [...thumbnailActions, 'New slide with layout', 'Change slide layout']) {
                const item = items.get(label);
                if (!item) continue;
                assert.equal(isMenuItemDisabled(item), true, label);
                item.click();
            }
            editor.key(editor.document.activeElement, 'Escape');
        }
        target.focus();
        editor.key(target, 'd', { ctrlKey: true });
        await setImmediate();
        assert.deepEqual(editor.requests, [get]);
    });
}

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

function sectionRevision(version, name = 'Review') {
    const data = identifiedRevision(version);
    delete data.presenceScope;
    data.deck.slides.forEach((slide, i) => Object.assign(slide, {
        sectionName: i ? name : 'Review', canRenameSection: true,
    }));
    return data;
}

test('Slides renames a section in place by member slide ID and restores the correct labels and focus', async t => {
    const editor = await openEditor(t, [sectionRevision('v1'), proof(sectionRevision('v2', 'Results')),
        proof(sectionRevision('v3')), proof(sectionRevision('v4', 'Results'))]);
    const { byId, document, key, requests } = editor;
    const rail = byId('thumbnails');
    const labels = () => [...rail.querySelectorAll('.thumbnail-section')].map(label => label.textContent);
    rail.lastElementChild.querySelector('.thumbnail-section').dispatchEvent(
        new document.defaultView.MouseEvent('dblclick', { bubbles: true }));
    const field = byId('section-name');
    assertSameNode(document.activeElement, field);
    assert.equal(field.value, 'Review');
    assert.deepEqual([field.selectionStart, field.selectionEnd], [0, 6]);
    editor.input('section-name', 'Results');
    assert.equal(unloadBlocked(editor), true);
    key(field, 'Enter');
    await setImmediate();
    assertNoNode(byId('section-name'));
    assert.equal(unloadBlocked(editor), false);
    assertSameNode(document.activeElement, rail.lastElementChild);
    assert.deepEqual(labels(), ['Review', 'Results', 'Results']);
    const buttons = [...rail.children];
    const text = editor.fields()[0];
    text.focus();
    text.setSelectionRange(1, 4, 'backward');
    const stage = byId('canvas').parentElement;
    stage.scrollTop = 90;
    rail.scrollTop = 45;
    byId('undo').click();
    await setImmediate();
    assert.deepEqual(labels(), ['Review', 'Review', 'Review']);
    byId('redo').click();
    await setImmediate();
    assert.deepEqual(labels(), ['Review', 'Results', 'Results']);
    buttons.forEach((button, index) => assertSameNode(rail.children[index], button));
    assertSameNode(editor.fields()[0], text);
    assertSameNode(document.activeElement, text);
    assert.deepEqual([text.selectionStart, text.selectionEnd, text.selectionDirection], [1, 4, 'backward']);
    assert.deepEqual([stage.scrollTop, rail.scrollTop], [90, 45]);
    assert.deepEqual(requests, [get, postEdit('v1', 'renameSection', 2, { slideId: 258, text: 'Results' }),
        restore('v2'), restore('v3')]);
});

test('Slides supports section rename from keyboard, menu and palette with Escape and blur', async t => {
    const editor = await openEditor(t, [sectionRevision('v1', null), proof(sectionRevision('v2', 'Forecast'))]);
    const { byId, document, key, requests } = editor;
    const button = byId('thumbnails').children[1];
    button.focus();
    assert.match(button.getAttribute('aria-keyshortcuts'), /F2/);
    key(button, 'F2');
    assert.equal(byId('section-name').value, '');
    editor.input('section-name', 'Discard');
    key(document.activeElement, 'Escape');
    assertSameNode(document.activeElement, button);
    assert.equal(unloadBlocked(editor), false);
    key(button, 'F10', { shiftKey: true });
    slideMenuItems(document).get('Rename section').click();
    assertSameNode(document.activeElement, byId('section-name'));
    key(document.activeElement, 'Enter');
    assert.deepEqual(requests, [get]);
    document.defaultView.eval(await readAsset('editor-commands.js'));
    document.querySelector('.editor-command-trigger').click();
    const search = document.querySelector('.editor-command-input');
    search.value = 'Rename section';
    search.dispatchEvent(new document.defaultView.Event('input', { bubbles: true }));
    key(search, 'Enter');
    assertSameNode(document.activeElement, byId('section-name'));
    editor.input('section-name', 'Forecast');
    byId('section-name').blur();
    await setImmediate();
    assert.deepEqual(requests, [get, postEdit('v1', 'renameSection', 1, { slideId: 257, text: 'Forecast' })]);
    assertThumbnailLabel(byId('thumbnails').children[1], 2, 'Forecast');
});

test('Slides keeps a pending section draft recoverable if a text save removes rename permission', async t => {
    const pending = Promise.withResolvers();
    const saved = sectionRevision('v2');
    saved.deck.slides[0].shapes[0].paragraphs[0].text = 'Changed title';
    delete saved.deck.slides[0].canRenameSection;
    const editor = await openEditor(t, [sectionRevision('v1'), () => pending.promise]);
    const { byId, document, key } = editor;
    editor.edit(0, 'Changed title');
    editor.save();
    await setImmediate();
    key(byId('thumbnails').firstElementChild, 'F2');
    editor.input('section-name', 'Proposed name');
    pending.resolve(Response.json(saved));
    await setImmediate();
    key(byId('section-name'), 'Enter');
    await setImmediate();
    assert.deepEqual(editor.requests, [get, post('v1', change(0, 'Changed title'))]);
    assert.equal(slideCommands(document).command('rename-section'), undefined);
    document.querySelector('.editor-recovery-action button').click();
    assert.match(byId('editor-recovery').querySelector('textarea').value, /Proposed name/);
});

test('Slides blocks section rename without permission and recovers a mismatched rename', async t => {
    const data = sectionRevision('v1');
    delete data.deck.slides[0].canRenameSection;
    const editor = await openEditor(t, [data, sectionRevision('v2')]);
    const { byId, document, key } = editor;
    const [first, second] = byId('thumbnails').children;
    assert.equal(slideCommands(document).command('rename-section'), undefined);
    key(first, 'F2');
    assertNoNode(byId('section-name'));
    rightClick(first);
    assert.equal(slideMenuItems(document).has('Rename section'), false);
    key(document.activeElement, 'Escape');
    key(second, 'F2');
    editor.input('section-name', 'Budget');
    key(document.activeElement, 'Enter');
    await setImmediate();
    assert.equal(byId('save-status').textContent, 'Reload required');
    document.querySelector('.editor-recovery-action button').click();
    const [local, original] = byId('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /Rename section\nBudget/);
    assert.match(original.value, /Section name\nReview/);
});

test('Slides labels every sectioned thumbnail and updates membership after a move', async t => {
    const original = identifiedRevision('v1');
    original.deck.slides[0].sectionName = '<Opening>';
    original.deck.slides[1].sectionName = 'Review';
    const moved = identifiedRevision('v2', [secondSlide, firstSlide, thirdSlide]);
    moved.deck.slides[0].sectionName = moved.deck.slides[1].sectionName = 'Review';
    const editor = await openEditor(t, [original, proof(moved), proof({ ...original, version: 'v3' })],
        { collaboration: true, observeThumbnails: true });
    const rail = editor.byId('thumbnails');
    const [first, second, third] = rail.children;
    editor.thumbnailObserver.show(second, true);
    const firstPreview = first.querySelector('.shape');
    const secondPreview = second.querySelector('.shape');
    const [field] = editor.fields();
    assertThumbnailLabel(first, 1, '<Opening>');
    assertThumbnailLabel(second, 2, 'Review');
    assertThumbnailLabel(third, 3);

    const { Event } = editor.document.defaultView;
    const dragStart = new Event('dragstart', { bubbles: true, cancelable: true });
    const dragData = [];
    Object.defineProperty(dragStart, 'dataTransfer', { value: {
        setData(type, value) { dragData.push([type, value]); },
    } });
    first.dispatchEvent(dragStart);
    assert.deepEqual(dragData, [['text/plain', 'Slide 1']]);
    first.dispatchEvent(new Event('dragend', { bubbles: true }));

    editor.menuAction('slide-actions', 'Move slide later');
    await setImmediate();

    const [previous, selected, next] = rail.children;
    assertSameNodes(rail.children, [second, first, third]);
    assertSameNodeSet(editor.thumbnailObserver.targets, [first, second, third]);
    assertSameNode(first.querySelector('.shape'), firstPreview);
    assertSameNode(second.querySelector('.shape'), secondPreview);
    assertNoNode(third.querySelector('.shape'));
    assertSameNode(editor.fields()[0], field);
    assert.equal(selected.getAttribute('aria-current'), 'true');
    assertThumbnailLabel(previous, 1, 'Review');
    assertThumbnailLabel(selected, 2, 'Review');
    assertThumbnailLabel(next, 3);
    assert.equal(editor.thumbnail(1), 'First slide');
    selected.focus();
    editor.key(selected, 'ArrowRight');
    assertSameNode(editor.document.activeElement, next);
    assert.equal(next.getAttribute('aria-current'), 'true');
    assert.equal(previous.getAttribute('aria-current'), null);
    previous.click();
    assert.deepEqual(editor.values(), [secondSlide[1]]);
    assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideMove', 0, { target: 1 })]);
    editor.byId('undo').click();
    await setImmediate();
    assert.deepEqual(editor.requests.at(-1), restore('v2'));
    assertThumbnailLabel(rail.children[0], 1, '<Opening>');
});

for (const [changeName, changeRevision, assertInstalled] of [
    ['text', data => { data.deck.slides[1].shapes[0].paragraphs[0].text = 'Updated by the server'; },
        editor => assert.deepEqual(editor.values(), ['Updated by the server'])],
    ['table', data => { data.deck.slides[1].shapes[1].table.rows[0].cells[0].text = 'Updated cell'; },
        editor => assert.equal(editor.byId('canvas').querySelector('td').textContent, 'Updated cell')],
    ['image', data => { data.deck.images[0] = 'data:image/png;base64,Ag=='; },
        editor => assert.match(editor.byId('canvas').querySelector('img').src, /Ag==$/)],
    ['permissions', data => { data.canEdit = false; },
        editor => assert.equal(editor.fields().length, 0)],
    ['order', data => { data.deck.slides.reverse(); },
        editor => assert.deepEqual(editor.values(), [firstSlide[1]])],
]) {
    test(`Slides installs a full revision when a move response has an unexpected ${changeName} change`, async t => {
        const initial = identifiedRevision('v1');
        initial.deck.images = ['data:image/png;base64,AQ=='];
        initial.deck.slides[0].shapes.push({
            ...shape([]), id: 2, table: { canEdit: true, columns: [10], rows: [
                { height: 10, cells: [{ column: 0, colSpan: 1, rowSpan: 1, text: 'Original cell' }] },
            ] },
        }, { ...shape([]), id: 3, drawing: { image: 0 } });
        const moved = structuredClone(initial);
        moved.version = 'v2';
        moved.csrfToken = 'token-v2';
        const [first, second, third] = moved.deck.slides;
        moved.deck.slides = [second, first, third];
        changeRevision(moved);
        const editor = await openEditor(t, [initial, moved], { collaboration: true, observeThumbnails: true });
        const rail = editor.byId('thumbnails');
        const oldButtons = [...rail.children];

        assert.equal(editor.menuAction('slide-actions', 'Move slide later'), true);
        await setImmediate();

        assert.deepEqual(editor.requests, [get, postEdit('v1', 'slideMove', 0, { target: 1 })]);
        assert.ok(oldButtons.every(button => !button.isConnected));
        assert.equal(editor.thumbnailObserver.targets.size, rail.children.length);
        assert.ok([...rail.children].every(node => editor.thumbnailObserver.targets.has(node)));
        assertInstalled(editor);
    });
}

test('Slides updates thumbnail names when a saved or refreshed revision clears sections', async t => {
    const original = identifiedRevision('v1');
    original.deck.slides[0].sectionName = 'Opening';
    original.deck.slides[1].sectionName = 'Review';
    const localFirst = [256, 'Updated title'];
    const saved = identifiedRevision('v2', [localFirst, secondSlide, thirdSlide]);
    saved.deck.slides[1].sectionName = 'Updated review';
    const remote = identifiedRevision('v3', [secondSlide, localFirst, thirdSlide]);
    const editor = await openEditor(t, [original, saved, remote], { collaboration: true });
    const rail = editor.byId('thumbnails');
    const [first, second] = rail.children;

    const observer = new rail.ownerDocument.defaultView.MutationObserver(() => {});
    observer.observe(second, { subtree: true, attributeFilter: ['aria-keyshortcuts', 'draggable', 'title'] });
    editor.edit(0, localFirst[1]);
    assert.equal(observer.takeRecords().length, 0, 'Typing should leave other thumbnail controls untouched');
    observer.disconnect();
    editor.save();
    await setImmediate();

    assertSameNode(rail.firstElementChild, first);
    assertThumbnailLabel(first, 1);
    assertThumbnailLabel(second, 2, 'Updated review');

    await editor.advance(5000, 'v3');

    assert.deepEqual(editor.requests, [get, post('v1', change(0, localFirst[1])), get]);
    assert.equal(rail.children.length, 3);
    [...rail.children].forEach((button, index) => assertThumbnailLabel(button, index + 1));
    assert.equal(rail.children[1].getAttribute('aria-current'), 'true');
});
