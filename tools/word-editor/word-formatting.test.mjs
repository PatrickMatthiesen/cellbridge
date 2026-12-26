import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, assertSameNodes } from './test-assets.mjs';
import {
    assets, run, paragraph, typography, imported, openWord, textNode, select, typeText, saveShortcut, press,
    change, hidePage, plain, reviewable, collaborative, revision, comment, wordCommands,
} from './word.fixture.mjs';

const documentStyles = [
    { id: 'Normal', name: 'Normal', align: 'left', canApply: true, editable: true,
        paragraph: { font: 'Carlito', size: 11, color: '#213740', after: 5.25 } },
    { id: 'Lead', name: 'Section introduction', align: 'left', canApply: true, editable: true,
        paragraph: { font: 'Carlito', size: 12, color: '#4C646C', keepNext: true, keepLines: true } },
    { id: 'Note', name: 'Project note', align: 'left', canApply: true, editable: true,
        paragraph: { font: 'Carlito', size: 10.5, color: '#16313C', fill: '#DFEFE9', before: 5, after: 5,
            lineHeight: 260 / 240, leftBorder: { width: 2.5, color: '#12665E', space: 8 } } },
    { id: 'Locked', name: 'Locked', canApply: false, editable: false },
    { id: 'Header', name: 'Header', align: 'left', canApply: false, editable: true,
        paragraph: { bold: true, size: 8.5, bottom: { width: 1, color: '#CCDAD6', space: 6 } } },
];

function styledDocument(ids = ['Note', 'Normal'], styles = documentStyles) {
    return { ...plain, layout: { styles, blocks: ids.map(styleId => ({
        paragraph: { ...styles.find(style => style.id === styleId).paragraph, styleId, canApplyStyle: true },
    })) } };
}

test('native style gallery applies exact document IDs to a mixed selection and restores it through undo', async t => {
    const fixture = await openWord(t, { data: styledDocument(), history: true,
        styleResponse: () => styledDocument(['Lead', 'Lead']) });
    const { editor, document, byId, saves } = fixture;
    const gallery = byId('word-style-gallery');
    const trigger = byId('word-style-expand');
    const selected = () => gallery.querySelector('[aria-pressed=true]')?.dataset.style;
    assert.equal(selected(), 'Note');
    assert.equal(trigger.getAttribute('aria-description'), 'Current style: Project note');
    assert.equal(gallery.querySelectorAll('[data-style]').length, documentStyles.length);
    assert.equal(gallery.querySelector('[data-style="Note"] span').style.borderLeftWidth, '2.5pt');
    assert.equal(gallery.querySelector('[data-style="Header"]').disabled, true);
    assert.equal(gallery.querySelector('[data-edit-style="Header"]').disabled, false);
    assert.equal(gallery.querySelector('[data-edit-style="Locked"]').disabled, true);
    select(fixture, textNode(fixture, editor.firstElementChild, 'First'), 2,
        textNode(fixture, editor.lastElementChild, 'Second'), 3);
    assert.equal(selected(), undefined);
    assert.equal(byId('word-style-edit').disabled, true);
    trigger.click();
    assertSameNode(document.activeElement, byId('style-normal'));
    press(fixture, document.activeElement, 'End');
    assert.equal(document.activeElement.dataset.editStyle, 'Header');
    press(fixture, document.activeElement, 'Home');
    press(fixture, gallery.querySelector('[data-style="Normal"]'), 'ArrowRight');
    assert.equal(document.activeElement.dataset.style, 'Lead');
    document.activeElement.click();
    await setImmediate();
    assert.deepEqual(saves[0].body, { version: 'revision-1', styleEdit: { kind: 'applyStyle', id: 'Lead', sources: [0, 1] } });
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assert.equal(selected(), 'Lead');
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSec');
    assert.equal(editor.firstElementChild.style.fontSize, '12pt');
    assert.equal(editor.firstElementChild.style.breakInside, 'avoid');
    assert.equal(editor.firstElementChild.style.breakAfter, 'avoid');
    byId('undo').click();
    await setImmediate();
    assert.equal(saves[1].body.restore, 'proof-2');
    assert.equal(selected(), undefined);
    assert.equal(editor.firstElementChild.style.borderLeftWidth, '2.5pt');
    byId('redo').click();
    await setImmediate();
    assert.equal(selected(), 'Lead');
});

test('a document that reserves all built-in styles keeps ordinary formatting without offering unsafe styles', async t => {
    const data = { ...plain, layout: { styles: [], blocks: [{}, {}], useBasicStyles: false } };
    const { document, byId } = await openWord(t, { data });
    assert.equal(document.querySelector('.word-styles').hidden, true);
    assert.equal(byId('word-style-expand').disabled, true);
    assertNoNode(document.querySelector('#word-style-gallery button'));
    assert.equal(document.querySelector('[data-mark="bold"]').disabled, false);
});

test('applying Normal to a plain paragraph without a default assigns the native style', async t => {
    const data = styledDocument(['Normal', 'Lead']);
    data.layout.blocks[0].paragraph = { canApplyStyle: true };
    const fixture = await openWord(t, { data, styleResponse: () => styledDocument(['Normal', 'Lead']) });
    const { editor, byId, saves } = fixture;
    select(fixture, textNode(fixture, editor.firstElementChild, 'First'), 2);
    assert.equal(byId('word-style-expand').getAttribute('aria-description'), 'No paragraph style');
    byId('style-normal').click();
    await setImmediate();
    assert.deepEqual(saves[0]?.body.styleEdit, { kind: 'applyStyle', id: 'Normal', sources: [0] });
    byId('style-normal').click();
    await setImmediate();
    assert.equal(saves.length, 1);
});

test('a custom style can enter and leave the document outline without changing its text or appearance', async t => {
    const styles = structuredClone(documentStyles);
    styles[2].canEditOutlineLevel = true;
    const fixture = await openWord(t, { data: styledDocument(undefined, styles), history: true,
        styleResponse: edit => {
            const updated = structuredClone(styles);
            updated[2].paragraph.outlineLevel = edit.properties.outlineLevel || null;
            return styledDocument(undefined, updated);
        } });
    const { editor, byId, document, saves } = fixture;
    const text = editor.firstElementChild.textContent;
    const level = document.querySelector('#word-style-fields [name="outlineLevel"]');
    const heading = () => byId('outline').querySelector('[data-level="4"] button');
    for (const [before, after] of [['0', '4'], ['4', '0']]) {
        byId('word-style-edit').click();
        assert.equal(level.parentElement.hidden, false);
        assert.equal(level.value, before);
        level.value = after;
        level.dispatchEvent(new fixture.window.Event('input', { bubbles: true }));
        byId('object-apply').click();
        await setImmediate();
        assert.deepEqual(saves.at(-1).body.styleEdit, { kind: 'updateStyle', id: 'Note',
            properties: { outlineLevel: Number(after) } });
        assert.equal(heading()?.textContent, after === '4' ? text : undefined);
        assert.equal(editor.firstElementChild.textContent, text);
        assert.equal(editor.firstElementChild.style.fontSize, '10.5pt');
    }
});

test('native style definition uses a nonmodal draft, sparse properties and refreshed previews', async t => {
    const styles = structuredClone(documentStyles);
    Object.assign(styles[2].paragraph, { size: 13.5, italic: true, keepLines: true, after: 6.25,
        leftBorder: { width: 2.5, color: '#334455', space: 8 } });
    const fixture = await openWord(t, { data: styledDocument(), history: true,
        styleResponse: () => styledDocument(['Note', 'Normal'], styles) });
    const { window, byId, document, saves, editor, status } = fixture;
    const edit = byId('word-style-edit');
    const dialog = byId('object-dialog');
    const fields = byId('word-style-fields');
    const field = name => fields.querySelector('[name="' + name + '"]');
    edit.click();
    assert.ok(dialog.open && dialog.hasAttribute('data-editor-panel'));
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assertSameNode(document.activeElement, field('font'));
    assert.ok(field('outlineLevel').disabled && field('outlineLevel').parentElement.hidden);
    assert.equal(field('size').value, '10.5');
    assert.equal(field('leftSpace').value, '8');
    assert.equal(field('fill').value, '#dfefe9');
    assert.equal(byId('object-apply').disabled, true);
    field('size').value = '13.5';
    field('italic').click();
    field('keepLines').click();
    field('after').value = '6.25';
    field('leftColor').value = '#334455';
    field('leftColor').dispatchEvent(new window.Event('input', { bubbles: true }));
    assert.equal(status(), 'dirty');
    assert.equal(byId('word-style-preview').style.fontStyle, 'italic');
    assert.equal(editor.firstElementChild.style.fontSize, '10.5pt');
    press(fixture, field('font'), 'Escape');
    assert.ok(dialog.open);
    assertSameNode(document.activeElement, byId('object-cancel'));
    byId('object-apply').click();
    await setImmediate();
    assert.deepEqual(saves[0].body, { version: 'revision-1', styleEdit: { kind: 'updateStyle', id: 'Note',
        properties: { size: 13.5, italic: true, keepLines: true, afterTwips: 125,
            leftBorder: { width: 2.5, color: '#334455', space: 8 } } } });
    assert.equal(dialog.open, false);
    assert.equal(status(), 'saved');
    assertSameNode(document.activeElement, editor);
    assert.equal(editor.firstElementChild.style.fontSize, '13.5pt');
    assert.equal(document.querySelector('[data-style="Note"] span').style.fontStyle, 'italic');
    byId('undo').click();
    await setImmediate();
    assert.equal(editor.firstElementChild.style.fontSize, '10.5pt');
    assert.equal(document.querySelector('[data-style="Note"] span').style.fontStyle, '');
});

test('editing a different native definition keeps the selected paragraph and flushes typing separately', async t => {
    const fixture = await openWord(t, { data: styledDocument(), history: true, styleResponse: () => ({}) });
    const { window, editor, byId, document, saves } = fixture;
    await typeText(fixture, textNode(fixture, editor.firstElementChild, 'First'), 0, 'New ');
    byId('word-style-expand').click();
    document.querySelector('[data-edit-style="Header"]').click();
    const fields = byId('word-style-fields');
    const field = name => fields.querySelector('[name="' + name + '"]');
    assert.equal(byId('object-title').textContent, 'Edit style · Header');
    assert.equal(field('bottomWidth').value, '1');
    assert.equal(field('bottomSpace').value, '6');
    field('bold').click();
    field('pageBreakBefore').click();
    field('bottomWidth').value = '0';
    field('lineRule').value = 'exact';
    field('lineRule').dispatchEvent(new window.Event('input', { bubbles: true }));
    field('line').value = '14.5';
    byId('object-apply').click();
    await setImmediate();
    assert.equal(saves.length, 2);
    assert.equal(saves[0].body.paragraphs[0].runs.map(r => r.text).join(''), 'New First');
    assert.equal(saves[1].token, 'token-2');
    assert.deepEqual(saves[1].body, { version: 'revision-2', styleEdit: { kind: 'updateStyle', id: 'Header',
        properties: { bold: false, pageBreakBefore: true, lineRule: 'exact', lineTwips: 290, bottomBorder: { width: 0 } } } });
    assert.equal(document.querySelector('#word-style-gallery [aria-pressed=true]').dataset.style, 'Note');
    assert.equal(editor.firstElementChild.textContent, 'New First');
});

test('native styles respect paragraph eligibility, write permissions and read-only mode', async t => {
    const data = styledDocument();
    data.layout.blocks[0].paragraph.canApplyStyle = false;
    const fixture = await openWord(t, { data });
    const { byId, document, saves } = fixture;
    assert.equal(byId('style-normal').disabled, true);
    assert.equal(byId('word-style-edit').disabled, false);
    change(fixture, byId('review-mode'), 'viewing');
    await setImmediate();
    assert.equal(byId('word-style-edit').disabled, true);
    assert.equal(byId('word-style-expand').disabled, true);
    assertNoNode(document.querySelector('#word-style-gallery button:enabled'));
    assert.deepEqual(saves, []);
    const locked = await openWord(t, { data: { ...styledDocument(), canWrite: false } });
    assert.equal(locked.byId('word-style-edit').disabled, true);
    assert.equal(locked.byId('style-normal').disabled, true);
});

test('native style apply remaps a shifted paragraph after typing and submits the latest history proof', async t => {
    const data = { ...styledDocument(), history: 'previous-proof' };
    const fixture = await openWord(t, { data, history: true, styleResponse: () => ({}) });
    const { editor, document, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 5);
    press(fixture, editor, 'Enter');
    select(fixture, textNode(fixture, editor, 'Second'), 3);
    document.querySelector('[data-style="Lead"]').click();
    await setImmediate();
    assert.equal(saves[0].body.paragraphs.length, 3);
    assert.deepEqual(saves[1], { token: 'token-2', body: { version: 'revision-2', history: 'proof-2',
        styleEdit: { kind: 'applyStyle', id: 'Lead', sources: [2] } } });
});

test('native style wheel scrolls one compact preview and leaves the expanded grid to scroll vertically', async t => {
    const fixture = await openWord(t, { data: styledDocument() });
    const { window, byId, document } = fixture;
    const gallery = byId('word-style-gallery');
    const buttons = [...gallery.querySelectorAll('[data-style]')];
    Object.defineProperties(gallery, { scrollWidth: { value: 480 }, clientWidth: { value: 96 } });
    Object.defineProperty(buttons[1], 'offsetLeft', { value: 96 });
    for (const [index, button] of buttons.entries()) {
        Object.defineProperty(button, 'offsetTop', { value: 40 * Math.floor(index / 2) });
    }
    const wheel = () => gallery.dispatchEvent(new window.WheelEvent('wheel', { deltaY: 40, cancelable: true }));
    assert.equal(wheel(), false);
    assert.equal(gallery.scrollLeft, 96);
    byId('word-style-expand').click();
    assert.equal(wheel(), true);
    assert.equal(gallery.scrollLeft, 96);
    assert.equal(gallery.querySelector('[data-edit-style="Note"]').hidden, false);
    assertSameNode(document.activeElement, buttons[2]);
    press(fixture, buttons[2], 'ArrowUp');
    assertSameNode(document.activeElement, buttons[0]);
    press(fixture, buttons[0], 'ArrowDown');
    assertSameNode(document.activeElement, buttons[2]);
});

test('a single-style gallery aligns with its strip and keeps both actions in the tab order', async t => {
    const fixture = await openWord(t, { data: styledDocument(['Normal', 'Normal'], documentStyles.slice(0, 1)) });
    const { editor, window, document, byId, saves } = fixture;
    const gallery = byId('word-style-gallery');
    const strip = gallery.parentElement;
    const apply = byId('style-normal');
    const edit = gallery.querySelector('[data-edit-style="Normal"]');
    const trigger = byId('word-style-expand');
    strip.getBoundingClientRect = () => new window.DOMRect(92, 56, 120, 48);
    trigger.getBoundingClientRect = () => new window.DOMRect(216, 64, 36, 36);
    assert.equal(strip.style.getPropertyValue('--style-total'), '1');
    assertSameNode(apply.parentElement, edit.parentElement);
    assert.equal(edit.hidden, true);
    assert.equal(edit.tabIndex, -1);
    const node = textNode(fixture, editor.firstElementChild, 'First');
    select(fixture, node, 1, node, 4);
    trigger.focus();
    press(fixture, trigger, 'ArrowDown');
    assert.equal(gallery.style.getPropertyValue('--gallery-width'), '120px');
    assert.equal(gallery.style.getPropertyValue('--gallery-left'), '92px');
    assert.equal(gallery.style.getPropertyValue('--gallery-top'), '56px');
    assertSameNode(document.activeElement, apply);
    assert.equal(edit.hidden, false);
    assert.equal(edit.tabIndex, 0);
    edit.focus();
    assert.equal(apply.tabIndex, 0);
    press(fixture, edit, 'Escape');
    assertSameNode(document.activeElement, trigger);
    assert.equal(edit.tabIndex, -1);
    press(fixture, trigger, 'ArrowDown');
    press(fixture, apply, 'F2');
    assert.equal(byId('object-title').textContent, 'Edit style · Normal');
    byId('object-cancel').click();
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'irs');
    assert.equal(saves.length, 0);
});

test('native style palette separates apply and edit, preserving the selected text and exact ID', async t => {
    const fixture = await openWord(t, { data: styledDocument(), styleResponse: () => styledDocument(['Lead', 'Normal']) });
    const { editor, window, document, byId, saves } = fixture;
    window.eval(await readFile(new URL('editor-commands.js', assets), 'utf8'));
    const query = () => {
        document.querySelector('.editor-command-trigger').click();
        const input = document.querySelector('.editor-command-input');
        input.value = 'section introduction';
        input.dispatchEvent(new window.Event('input', { bubbles: true }));
        return [...document.querySelectorAll('#editor-command-results [role="option"]')];
    };
    select(fixture, textNode(fixture, editor, 'First'), 1, textNode(fixture, editor, 'First'), 4);
    const results = query();
    assert.equal(results.length, 2);
    results.find(item => item.textContent.startsWith('Apply')).click();
    await setImmediate();
    assert.deepEqual(saves[0].body.styleEdit, { kind: 'applyStyle', id: 'Lead', sources: [0] });
    assert.equal(document.getSelection().toString(), 'irs');
    const next = query();
    assert.equal(next.length, 2);
    next.find(item => item.textContent.startsWith('Edit')).click();
    assert.equal(byId('object-title').textContent, 'Edit style · Section introduction');
    assert.equal(saves.length, 1);
});

test('native style commands open the requested definition and preserve a rejected draft', async t => {
    const fixture = await openWord(t, { data: styledDocument(), beforeSave: () =>
        Response.json({ error: 'The style is locked.' }, { status: 422 }) });
    const { byId, document, window, saves } = fixture;
    const commands = wordCommands(fixture).items.filter(item => item.label === 'Edit Section introduction style');
    assert.equal(commands.length, 1);
    commands[0].run();
    const dialog = byId('object-dialog');
    assert.equal(byId('object-title').textContent, 'Edit style · Section introduction');
    const size = byId('word-style-size');
    size.value = '0';
    size.dispatchEvent(new window.Event('input', { bubbles: true }));
    byId('object-apply').click();
    assertSameNode(document.activeElement, size);
    assert.equal(saves.length, 0);
    size.value = '14';
    size.dispatchEvent(new window.Event('input', { bubbles: true }));
    byId('object-apply').click();
    await setImmediate();
    assert.equal(saves[0].body.styleEdit.id, 'Lead');
    assert.deepEqual(saves[0].body.styleEdit.properties, { size: 14 });
    assert.equal(byId('object-error').textContent, 'The style is locked.');
    assert.equal(dialog.open, true);
    assert.equal(size.value, '14');
    byId('object-cancel').click();
    assert.equal(dialog.open, false);
    assert.equal(byId('word-style-fields').disabled, true);
});

test('native style gallery never applies to a stale caret while browsing a protected paragraph', async t => {
    const data = styledDocument();
    data.paragraphs = [data.paragraphs[0], paragraph(1, [run('Protected caption', null)], 'Protected')];
    data.layout.blocks[1].paragraph.canApplyStyle = false;
    const fixture = await openWord(t, { data });
    const { editor, byId, document, saves } = fixture;
    editor.lastElementChild.focus();
    byId('word-style-expand').click();
    assert.equal(document.activeElement.dataset.editStyle, 'Normal');
    assert.equal(byId('style-normal').getAttribute('aria-pressed'), 'true');
    assert.equal(document.querySelector('[data-style="Lead"]').disabled, true);
    press(fixture, document.activeElement, 'Escape');
    editor.focus();
    assert.equal(document.querySelector('[data-style="Lead"]').disabled, false);
    assert.equal(saves.length, 0);
});

test('style gallery keyboard navigation preserves selection and applies the focused preview', async t => {
    const fixture = await openWord(t, { data: plain, phone: true });
    const { editor, document, byId, status, saves } = fixture;
    const trigger = byId('word-style-expand');
    const gallery = byId('word-style-gallery');
    const normal = byId('style-normal');
    const toolbar = byId('tools');
    assert.equal(trigger.getAttribute('aria-controls'), gallery.id);
    const node = textNode(fixture, editor.lastElementChild, 'Second');
    select(fixture, node, 1, node, 5);
    press(fixture, editor, 'F10', { altKey: true });
    assert.ok(toolbar.contains(document.activeElement));
    trigger.focus();
    press(fixture, trigger, 'ArrowDown');
    assert.equal(trigger.getAttribute('aria-expanded'), 'true');
    assertSameNode(document.activeElement, normal);
    // On a phone the floating gallery extends left of the strip's scroll button.
    const strip = byId('editor-toolstrip');
    Object.defineProperties(strip, { clientWidth: { value: 250 }, scrollWidth: { value: 900 } });
    strip.getBoundingClientRect = () => new fixture.window.DOMRect(30, 80, 250, 40);
    strip.scrollLeft = 600;
    normal.getBoundingClientRect = () => new fixture.window.DOMRect(8, 84, 100, 40);
    press(fixture, normal, 'End');
    assertSameNode(document.activeElement, byId('style-quote'));
    assert.equal(strip.scrollLeft, 600);
    press(fixture, document.activeElement, 'Escape');
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, trigger);
    assert.equal(status(), 'saved');
    press(fixture, trigger, 'Escape');
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'econ');
    normal.focus();
    press(fixture, normal, 'ArrowRight');
    assertSameNode(document.activeElement, byId('style-heading1'));
    assertSameNode(gallery.querySelector('[aria-pressed=true]'), normal);
    assert.equal(document.activeElement.tabIndex, 0);
    document.activeElement.click();
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'econ');
    assert.equal(editor.lastElementChild.tagName, 'H1');
    assert.equal(gallery.querySelector('[aria-pressed=true]').id, 'style-heading1');
    assert.equal(byId('font-size').selectedOptions[0].textContent, '21 pt');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [plain.paragraphs[0], { ...plain.paragraphs[1], style: 'heading1' }]);
});

test('expansion uses the same five gallery buttons and closes when editing is disabled', async t => {
    const fixture = await openWord(t, { data: plain });
    const { byId, document, editor } = fixture;
    const gallery = byId('word-style-gallery');
    const trigger = byId('word-style-expand');
    const buttons = [...gallery.querySelectorAll('button')];
    assert.equal(gallery.hidden, false);
    assert.deepEqual(buttons.map(button => button.textContent), ['Normal', 'Heading 1', 'Heading 2', 'Heading 3', 'Quote']);
    assertSameNode(gallery.querySelector('[aria-pressed="true"]'), buttons[0]);

    const node = textNode(fixture, editor.lastElementChild, 'Second');
    select(fixture, node, 1, node, 5);
    buttons[1].click();
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'econ');
    assert.equal(editor.lastElementChild.tagName, 'H1');
    assertSameNode(gallery.querySelector('[aria-pressed="true"]'), buttons[1]);
    assert.equal(trigger.getAttribute('aria-description'), 'Current style: Heading 1');

    trigger.click();
    assert.equal(gallery.hasAttribute('data-expanded'), true);
    assertSameNode(document.activeElement, buttons[1]);
    assertSameNodes([...gallery.querySelectorAll('button')], buttons);
    buttons[3].click();
    assert.equal(editor.lastElementChild.tagName, 'H3');
    assertSameNode(gallery.querySelector('[aria-pressed="true"]'), buttons[3]);
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assertSameNode(document.activeElement, editor);
    assert.equal(trigger.getAttribute('aria-description'), 'Current style: Heading 3');

    await saveShortcut(fixture);
    trigger.click();
    change(fixture, byId('review-mode'), 'viewing');
    await setImmediate();
    assert.equal(trigger.disabled, true);
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    assert.ok(buttons.every(button => button.disabled));
});

test('Alt+F10 and Escape work without the shared toolbar script', async t => {
    const fixture = await openWord(t, { data: plain, loadToolbar: false });
    const { editor, document, byId } = fixture;
    const node = textNode(fixture, editor.lastElementChild, 'Second');
    select(fixture, node, 1, node, 5);
    press(fixture, editor, 'F10', { altKey: true });
    assertSameNode(document.activeElement, byId('format-painter'));
    press(fixture, document.activeElement, 'Escape');
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().toString(), 'econ');
});

test('pointer activation preserves the selection, respects mixed styles and closes on outside interaction', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, window, document, byId } = fixture;
    const trigger = byId('word-style-expand');
    const gallery = byId('word-style-gallery');
    trigger.click();
    document.body.dispatchEvent(new window.PointerEvent('pointerdown', { bubbles: true, pointerType: 'touch' }));
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    trigger.click();
    byId('font-family').focus();
    assert.equal(trigger.getAttribute('aria-expanded'), 'false');
    for (const [style, size] of [['heading2', 17], ['heading3', 14]]) {
        trigger.click();
        byId('style-' + style).firstElementChild.click();
        assert.equal(byId('font-size').selectedOptions[0].textContent, `${size} pt`);
    }
    select(fixture, textNode(fixture, editor.firstElementChild, 'First'), 2,
        textNode(fixture, editor.lastElementChild, 'Second'), 3);
    assert.equal(trigger.getAttribute('aria-description'), 'Mixed styles');
    assert.equal(byId('font-size').dataset.source, 'mixed');
    assert.equal(byId('font-family').dataset.source, 'inherited');
    change(fixture, byId('font-size'), '');
    assert.equal(byId('font-size').selectedOptions[0].textContent, 'Mixed');
    trigger.click();
    assertNoNode(gallery.querySelector('[aria-pressed=true]'));
    byId('style-quote').click();
    assert.equal(editor.querySelectorAll('blockquote').length, 2);
    assert.equal(byId('font-size').selectedOptions[0].textContent, '12 pt');
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSec');
});

test('style samples use the same typography as the document', async t => {
    const { editor, byId, document, window } = await openWord(t, { data: plain });
    const sheet = document.createElement('style');
    sheet.textContent = await readFile(new URL('word.css', assets), 'utf8');
    document.head.append(sheet);
    for (const style of ['normal', 'heading1', 'heading2', 'heading3', 'quote']) {
        byId('word-style-expand').click();
        const sample = byId('style-' + style).firstElementChild;
        const preview = window.getComputedStyle(sample);
        sample.click();
        const applied = window.getComputedStyle(editor.firstElementChild);
        for (const property of ['fontFamily', 'fontSize', 'fontStyle', 'fontWeight', 'color', 'borderLeftWidth']) {
            assert.equal(preview[property], applied[property], `${style} ${property}`);
        }
    }
});

test('font controls and color stripe reflect the imported paragraph style and direct overrides', async t => {
    const fixture = await openWord(t, { data: {
        ...plain,
        layout: { blocks: [{ paragraph: { font: 'Carlito', size: 10.5, color: '#334455' } }, {}] },
    } });
    const { editor, byId } = fixture;
    const font = byId('font-family');
    const size = byId('font-size');
    const color = byId('text-color');
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    assert.equal(font.selectedOptions[0].textContent, 'Carlito');
    assert.equal(size.selectedOptions[0].textContent, '10.5 pt');
    assert.equal(color.value, '#334455');
    change(fixture, font, 'Aptos');
    assert.equal(font.dataset.source, 'explicit');
    change(fixture, font, '');
    assert.equal(font.selectedOptions[0].textContent, 'Carlito');
    select(fixture, textNode(fixture, editor, 'First'), 1, textNode(fixture, editor, 'Second'), 3);
    assert.equal(font.dataset.source, 'mixed');
    assert.equal(size.dataset.source, 'mixed');
    assert.equal(color.parentElement.hasAttribute('data-mixed'), true);
});

test('the font controls distinguish custom values, inherited values and mixed selections', async t => {
    const fixture = await openWord(t, { data: {
        ...plain,
        paragraphs: [paragraph(0, [run('A', 0, { font: 'Cambria', size: 11.5 }), run('B', 1)])],
    } });
    const { editor, byId } = fixture;
    const font = byId('font-family');
    const size = byId('font-size');
    assert.equal(font.value, 'Cambria');
    assert.equal(size.value, '11.5');
    select(fixture, textNode(fixture, editor, 'A'), 0, textNode(fixture, editor, 'B'), 1);
    for (const control of [font, size]) {
        assert.equal(control.dataset.source, 'mixed');
        assert.equal(control.selectedOptions[0].textContent, 'Mixed');
        change(fixture, control, '');
        assert.equal(control.dataset.source, 'inherited');
    }
});

test('the highlight palette supports keyboard navigation without changing the backward selection', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, document, byId, saves, status } = fixture;
    const trigger = byId('text-highlight');
    const options = byId('highlight-options');
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 4, first, 1);
    trigger.focus();
    press(fixture, trigger, ' ');
    assert.equal(trigger.getAttribute('aria-expanded'), 'true');
    assert.deepEqual([...options.children].map(option => option.getAttribute('aria-label') ?? option.textContent), [
        'Yellow', 'Green', 'Cyan', 'Magenta', 'Red', 'Blue', 'Dark yellow', 'Light gray', 'Black', 'No color',
    ]);
    press(fixture, trigger, 'Home');
    press(fixture, trigger, 'ArrowDown');
    press(fixture, trigger, 'ArrowRight');
    assert.equal(trigger.getAttribute('aria-activedescendant'), 'highlight-blue');
    press(fixture, trigger, 'Escape');
    assert.equal(options.hidden, true);
    assertSameNode(document.activeElement, trigger);
    assert.equal(status(), 'saved');
    press(fixture, trigger, 'Enter');
    press(fixture, trigger, 'Home');
    press(fixture, trigger, 'ArrowRight');
    press(fixture, trigger, 'Enter');
    assertSameNode(document.activeElement, editor);
    const selection = document.getSelection();
    assert.equal(selection.toString(), 'irs');
    const prefix = document.createRange();
    prefix.setStart(editor.firstElementChild, 0);
    prefix.setEnd(selection.anchorNode, selection.anchorOffset);
    assert.equal(prefix.toString(), 'Firs');
    prefix.setEnd(selection.focusNode, selection.focusOffset);
    assert.equal(prefix.toString(), 'F');
    assert.equal(trigger.style.getPropertyValue('--highlight-color'), '#00ff00');
    assert.equal(options.querySelector('[aria-selected="true"]').id, 'highlight-green');
    assert.equal(editor.querySelector('[style*="background-color"]').style.backgroundColor, 'rgb(0, 255, 0)');
    assert.equal(status(), 'dirty');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        paragraph(0, [run('F', 0), run('irs', 0, { highlight: 'green' }), run('t', 0)]), plain.paragraphs[1],
    ]);
});

test('No color removes a black highlight and stays distinguishable through save and undo', async t => {
    const original = paragraph(0, [run('First', 0, { highlight: 'black' })]);
    const fixture = await openWord(t, { data: { ...plain, paragraphs: [original] } });
    const { editor, byId, document, saves } = fixture;
    const text = textNode(fixture, editor, 'First');
    const trigger = byId('text-highlight');
    select(fixture, text, 0, text, 5);
    assert.equal(trigger.dataset.value, 'black');
    assert.equal(byId('highlight-black').getAttribute('aria-selected'), 'true');
    assert.equal(editor.querySelector('[style*="background-color"]').style.backgroundColor, 'rgb(0, 0, 0)');

    trigger.click();
    byId('highlight-none').click();
    assert.equal(trigger.dataset.value, 'none');
    assert.equal(trigger.style.getPropertyValue('--highlight-color'), '');
    assert.equal(byId('highlight-none').getAttribute('aria-selected'), 'true');
    assert.equal(byId('highlight-black').getAttribute('aria-selected'), 'false');
    assertNoNode(editor.querySelector('[style*="background-color"]'));
    assert.equal(document.getSelection().toString(), 'First');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [paragraph(0, [run('First', 0, { highlight: 'none' })])]);
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(byId('highlight-black').getAttribute('aria-selected'), 'true');
});

test('clear formatting clears mixed highlights and keeps imported line spacing and protected metadata', async t => {
    const table = {
        ...paragraph(1, [run('Protected', 0, { highlight: 'darkMagenta' })], 'Protected content'),
        lineRule: 'atLeast',
        lineTwips: 485,
        serverMetadata: { table: true },
    };
    const fixture = await openWord(t, { data: {
        ...plain,
        paragraphs: [{ ...paragraph(0, [
            run('Red', 0, { highlight: 'red', bold: true }), run(' plain', 1),
        ]), lineSpacing: 1.25 }, table, paragraph(2, [run('Next', 0)])],
    } });
    const { editor, byId, document, saves, window } = fixture;
    const [first, protectedBlock] = editor.children;
    assert.equal(protectedBlock.style.lineHeight, '24.25pt');
    assert.equal(protectedBlock.querySelector('span').style.backgroundColor, 'rgb(128, 0, 128)');
    const red = textNode(fixture, first, 'Red');
    const plainText = textNode(fixture, first, ' plain');
    select(fixture, red, 0, plainText, 6);
    assert.equal(byId('text-highlight').dataset.value, 'mixed');
    assertNoNode(byId('highlight-options').querySelector('[aria-selected="true"]'));
    assert.equal(byId('spacing-value').textContent, '1.25');
    byId('clear-format').click();
    assertNoNode(first.querySelector('[style*="background-color"], strong'));
    assert.equal(byId('text-highlight').dataset.value, 'none');
    assert.equal(first.style.lineHeight, '1.25');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        { ...paragraph(0, [run('Red', 0, { highlight: 'none' }), run(' plain', 1)]), lineSpacing: 1.25 },
        table,
        paragraph(2, [run('Next', 0)]),
    ]);
    select(fixture, textNode(fixture, first, 'Red'), 0, textNode(fixture, editor, 'Next'), 3);
    assert.equal(byId('text-highlight').disabled, true);
    assert.equal(byId('line-spacing').disabled, true);
    select(fixture, textNode(fixture, first, 'Red'), 1);
    assert.equal(byId('text-highlight').disabled, false);
    protectedBlock.focus();
    const protectedText = textNode(fixture, protectedBlock, 'Protected');
    document.getSelection().setBaseAndExtent(protectedText, 0, protectedText, 3);
    document.dispatchEvent(new window.Event('selectionchange'));
    assert.equal(byId('text-highlight').disabled, true);
    assert.equal(byId('line-spacing').disabled, true);
    select(fixture, textNode(fixture, editor, 'Next'), 2);
    assert.equal(byId('text-highlight').disabled, false);
    assert.equal(byId('line-spacing').disabled, false);
});

test('the eraser applies Normal to complete paragraphs and clears only selected text at the edges', async t => {
    const paragraphs = [
        { ...paragraph(0, [run('First', 0, { bold: true })]), style: 'heading1' },
        { ...paragraph(1, [run('Second', 0, { italic: true })]), style: 'heading2', align: 'center', lineSpacing: 1.5 },
        { ...paragraph(2, [run('Third', 0, { highlight: 'yellow' })]), style: 'quote' },
    ];
    const fixture = await openWord(t, { data: { ...plain, paragraphs } });
    const { byId, editor, document, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'Third'), 2, textNode(fixture, editor, 'First'), 2);
    byId('clear-format').click();
    assert.deepEqual([...editor.children].map(block => block.tagName), ['H1', 'P', 'BLOCKQUOTE']);
    assert.equal(editor.firstElementChild.querySelector('strong').textContent, 'Fi');
    assert.equal(editor.lastElementChild.querySelector('[style*="background-color"]').textContent, 'ird');
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSecondTh');
    assert.equal(document.getSelection().anchorNode.textContent, 'Th');
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.deepEqual([...editor.children].map(block => block.tagName), ['H1', 'H2', 'BLOCKQUOTE']);
    assert.equal(editor.querySelector('em').textContent, 'Second');
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        { ...paragraphs[0], runs: [run('Fi', 0, { bold: true }), run('rst', 0)] },
        { ...paragraphs[1], style: 'normal', runs: [run('Second', 0)] },
        { ...paragraphs[2], runs: [run('Th', 0, { highlight: 'none' }), run('ird', 0, { highlight: 'yellow' })] },
    ]);
});

test('Ctrl+Space keeps the heading style while the eraser at a caret resets the paragraph', async t => {
    const heading = { ...paragraph(0, [run('First', 0, { bold: true })]), style: 'heading1' };
    const fixture = await openWord(t, { data: {
        ...plain,
        paragraphs: [heading, plain.paragraphs[1]],
        layout: { blocks: [{ paragraph: { size: 28, bold: true, left: 18 } }, {}] },
    } });
    const { byId, editor, document, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    press(fixture, editor, ' ', { ctrlKey: true });
    assert.equal(editor.firstElementChild.tagName, 'H1');
    assert.equal(editor.firstElementChild.style.fontSize, '28pt');
    assertNoNode(editor.querySelector('strong'));
    press(fixture, editor, 'z', { ctrlKey: true });
    select(fixture, textNode(fixture, editor, 'First'), 2);
    byId('clear-format').click();
    assert.equal(editor.firstElementChild.tagName, 'P');
    assert.equal(editor.firstElementChild.style.fontSize, '');
    assert.equal(editor.firstElementChild.style.marginLeft, '18pt');
    assertNoNode(editor.querySelector('strong'));
    assert.equal(document.getSelection().anchorOffset, 2);
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [plain.paragraphs[0], plain.paragraphs[1]]);
});

test('Word renders every named highlight, including colors outside the palette', async t => {
    const colors = [
        'black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue', 'darkCyan',
        'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray', 'none',
    ];
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [paragraph(0, colors.map((highlight, index) => run(highlight, index, { highlight })))],
    } });
    const { editor, byId } = fixture;
    assert.deepEqual([...editor.querySelectorAll('[style*="background-color"]')].map(span => span.textContent), colors.slice(0, -1));
    const darkBlue = textNode(fixture, editor, 'darkBlue');
    select(fixture, darkBlue, 1);
    assert.equal(byId('text-highlight').style.getPropertyValue('--highlight-color'), '#000080');
    assert.equal(byId('text-highlight').getAttribute('aria-description'), 'dark blue');
    assertNoNode(byId('highlight-options').querySelector('[aria-selected="true"]'));
});

test('undo after saving a direct highlight removes the property and redo restores the color', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, byId, saves, status } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 3);
    byId('text-highlight').click();
    byId('highlight-green').click();
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[0].runs, [
        run('Fir', 0, { highlight: 'green' }), run('st', 0),
    ]);
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(status(), 'dirty');
    assert.equal(byId('text-highlight').dataset.value, 'none');
    assertNoNode(editor.querySelector('[style*="background-color"]'));
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs[0].runs, [run('First', 0, { highlight: 'inherit' })]);
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    assert.equal(status(), 'dirty');
    await saveShortcut(fixture);
    assert.deepEqual(saves[2].body.paragraphs[0].runs, [
        run('Fir', 0, { highlight: 'green' }), run('st', 0),
    ]);
});

test('undo after saving a direct highlight restores an explicit No color', async t => {
    const original = paragraph(0, [run('First', 0, { highlight: 'none' })]);
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [original, plain.paragraphs[1]],
    } });
    const { editor, byId, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 0, first, 5);
    byId('text-highlight').click();
    byId('highlight-green').click();
    await saveShortcut(fixture);
    assert.equal(saves[0].body.paragraphs[0].runs[0].highlight, 'green');

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(byId('text-highlight').dataset.value, 'none');
    assertNoNode(editor.querySelector('[style*="background-color"]'));
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs[0], original);
});

test('typing after Enter in unhighlighted text stays unhighlighted and the new text can be highlighted and cleared', async t => {
    const original = paragraph(0, [run('First', 0, { highlight: 'yellow' }), run(' plain', 1)]);
    const fixture = await openWord(t, { data: { ...plain, paragraphs: [original, plain.paragraphs[1]] } });
    const { editor, document, byId, saves, status } = fixture;
    select(fixture, textNode(fixture, editor, ' plain'), 6);
    press(fixture, editor, 'Enter');
    assert.equal(byId('text-highlight').dataset.value, 'none');
    const newBlock = editor.children[1];
    assert.ok(newBlock.contains(document.getSelection().anchorNode));
    await typeText(fixture, newBlock, 0, 'New text');
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[0].body.paragraphs, [
        original, paragraph(null, [run('New text', null)]), plain.paragraphs[1],
    ]);
    assertNoNode(newBlock.querySelector('[style*="background-color"]'));

    const added = textNode(fixture, newBlock, 'New text');
    select(fixture, added, 0, added, added.length);
    byId('text-highlight').click();
    byId('highlight-green').click();
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[1].body.paragraphs[1], paragraph(1, [run('New text', 0, { highlight: 'green' })]));
    assert.equal(newBlock.querySelector('[style*="background-color"]').style.backgroundColor, 'rgb(0, 255, 0)');

    byId('text-highlight').click();
    byId('highlight-none').click();
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[2].body.paragraphs[1], paragraph(1, [run('New text', 0, { highlight: 'none' })]));
    assertNoNode(newBlock.querySelector('[style*="background-color"]'));
});

test('a highlight chosen at the caret is saved only when new text uses it', async t => {
    const fixture = await openWord(t, { data: plain });
    const { editor, byId, saves, status } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 2);
    byId('text-highlight').click();
    byId('highlight-dark-yellow').click();
    assert.equal(status(), 'saved');
    assert.equal(byId('text-highlight').dataset.value, 'darkYellow');
    let optionChanges = 0;
    const observer = new fixture.window.MutationObserver(records => { optionChanges += records.length; });
    for (const id of ['highlight-options', 'spacing-options']) {
        observer.observe(byId(id), { subtree: true, attributeFilter: ['aria-selected', 'aria-disabled'] });
    }
    await typeText(fixture, first, 2, '!');
    observer.disconnect();
    assert.equal(optionChanges, 0, 'typing with the same format leaves the picker options alone');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[0], paragraph(0, [
        run('Fi', 0), run('!', 0, { highlight: 'darkYellow' }), run('rst', 0),
    ]));
});

test('line spacing applies across a mixed selection and splits preserve the new multiple and highlight', async t => {
    const second = { ...plain.paragraphs[1], lineSpacing: 2 };
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [paragraph(0, [run('First', 0, { highlight: 'darkYellow' })]), second],
    } });
    const { byId, document, editor, saves, status } = fixture;
    const trigger = byId('line-spacing');
    const first = textNode(fixture, editor, 'First');
    const next = textNode(fixture, editor, 'Second');
    select(fixture, first, 2, next, 3);
    assert.equal(byId('spacing-value').textContent, 'Mixed');
    trigger.focus();
    press(fixture, trigger, 'ArrowDown');
    assert.equal(trigger.getAttribute('aria-activedescendant'), 'spacing-single');
    assertNoNode(byId('spacing-options').querySelector('[aria-selected="true"]'));
    assertNoNode(byId('spacing-value').closest('[hidden]'));
    press(fixture, trigger, 'End');
    press(fixture, trigger, 'Escape');
    assert.equal(status(), 'saved');
    press(fixture, trigger, 'Home');
    press(fixture, trigger, 'ArrowDown');
    press(fixture, trigger, 'Enter');
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'rstSec');
    assert.equal(byId('spacing-value').textContent, '1.15');
    assert.equal(byId('spacing-options').querySelector('[aria-selected="true"]').id, 'spacing-1-15');
    assert.deepEqual([...editor.children].map(block => block.style.lineHeight), ['1.15', '1.15']);
    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(status(), 'saved');
    assert.deepEqual([...editor.children].map(block => block.style.lineHeight), ['', '2']);
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    select(fixture, textNode(fixture, editor, 'First'), 2);
    press(fixture, editor, 'Enter');
    assert.deepEqual([...editor.children].map(block => block.style.lineHeight), ['1.15', '1.15', '1.15']);
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        { ...paragraph(0, [run('Fi', 0, { highlight: 'darkYellow' })]), lineSpacing: 1.15 },
        { ...paragraph(null, [run('rst', null, { highlight: 'darkYellow' })]), lineSpacing: 1.15 },
        { ...second, lineSpacing: 1.15 },
    ]);
});

test('the line spacing menu reports inherited values and can restore them after a direct override', async t => {
    const data = {
        ...plain,
        layout: { blocks: [{ paragraph: { lineHeight: 1.15 } }, { paragraph: { exactLineHeight: 17 } }] }
    };
    const fixture = await openWord(t, { data });
    const { editor, byId, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    const second = textNode(fixture, editor, 'Second');
    select(fixture, first, 1);
    assert.equal(byId('spacing-value').textContent, '1.15 from style');
    select(fixture, second, 1);
    assert.equal(byId('spacing-value').textContent, 'Exactly 17 pt from style');
    select(fixture, first, 1, second, 2);
    assert.equal(byId('spacing-value').textContent, 'Mixed');
    byId('line-spacing').click();
    byId('spacing-double').click();
    await saveShortcut(fixture);
    assert.equal(byId('spacing-value').textContent, '2');
    byId('line-spacing').click();
    byId('spacing-style').click();
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs.map(p => p.lineRule), ['inherit', 'inherit']);
    assert.equal(byId('spacing-value').textContent, 'Mixed');
});

test('page break actions split styled text at the caret and survive save, undo and redo', async t => {
    const first = { ...plain.paragraphs[0], settings: { afterTwips: 160 }, lineRule: 'exact', lineTwips: 370,
        runs: [run('First', 0, { bold: true, highlight: 'yellow' })] };
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [first, plain.paragraphs[1]],
        layout: { blocks: [{ paragraph: { font: 'Georgia', inherited: { left: 12 } } }, {}] },
    } });
    const { editor, byId, saves, document } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 2);
    press(fixture, editor, 'Enter', { metaKey: true });
    const blocks = () => [...editor.querySelectorAll(':scope > p')];
    assert.deepEqual(blocks().map(block => block.textContent), ['Fi', 'rst', 'Second']);
    assert.equal(blocks()[1].style.marginLeft, '12pt');
    assert.match(blocks()[1].style.fontFamily, /Georgia/);
    assert.equal(blocks()[1].querySelector('strong').textContent, 'rst');
    assert.equal(blocks()[1].hasAttribute('data-page-start'), true);
    assert.equal(document.getSelection().anchorOffset, 0);
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs[1], {
        ...paragraph(null, [run('rst', null, { bold: true, highlight: 'yellow' })]),
        splitFrom: 0, lineRule: 'exact', lineTwips: 370, settings: { afterTwips: 160, pageBreakBefore: true },
    });

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.deepEqual(blocks().map(block => block.textContent), ['First', 'Second']);
    await saveShortcut(fixture);
    assert.equal(saves[1].body.paragraphs.length, 2);
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    assert.equal(blocks()[1].hasAttribute('data-page-start'), true);
    await saveShortcut(fixture);
    assert.equal(saves[2].body.paragraphs[1].splitFrom, 0);

    select(fixture, textNode(fixture, editor, 'rst'), 1);
    byId('line-spacing').click();
    byId('paragraph-settings').click();
    assert.equal(byId('paragraph-page-break').value, 'true');
    change(fixture, byId('paragraph-page-break'), 'style');
    byId('paragraph-apply').click();
    assert.equal(blocks()[1].hasAttribute('data-page-start'), false);
    await saveShortcut(fixture);
    assert.deepEqual(saves[3].body.paragraphs[1].settings, { afterTwips: 160 });

    select(fixture, textNode(fixture, editor, 'Second'), 0);
    byId('insert-page-break').click();
    assert.deepEqual(blocks().map(block => block.textContent), ['Fi', 'rst', '', 'Second']);
    assert.equal(blocks()[3].hasAttribute('data-page-start'), true);
});

test('paragraph settings edit only chosen fields in a mixed selection and restore style values', async t => {
    const inherited = { before: 6, after: 3, left: 12, right: 4, breakBefore: true };
    const first = {
        ...plain.paragraphs[0], lineSpacing: 1.75, settings: { beforeTwips: 200, leftTwips: -60, pageBreakBefore: false },
    };
    const second = { ...plain.paragraphs[1], lineRule: 'exact', lineTwips: 420, settings: { leftTwips: 240 } };
    const fixture = await openWord(t, { data: {
        ...plain, paragraphs: [first, second], layout: { blocks: [
            { paragraph: { ...inherited, before: 10, left: -3, breakBefore: false, minimumLineHeight: 16, inherited } },
            { paragraph: { left: 12, exactLineHeight: 18, inherited: { left: 8 } } },
        ] },
    } });
    const { editor, byId, saves, document } = fixture;
    select(fixture, textNode(fixture, editor, 'Second'), 3, textNode(fixture, editor, 'First'), 1);
    byId('line-spacing').click();
    press(fixture, byId('line-spacing'), 'Tab');
    assertSameNode(document.activeElement, byId('paragraph-settings'));
    byId('paragraph-settings').click();
    assert.equal(byId('paragraph-before').placeholder, 'Mixed');
    assert.equal(byId('paragraph-left').placeholder, 'Mixed');
    assert.equal(byId('paragraph-line-rule').value, 'mixed');
    change(fixture, byId('paragraph-right'), '8.5');
    change(fixture, byId('paragraph-line-rule'), 'atLeast');
    change(fixture, byId('paragraph-line-value'), '26.25');
    byId('paragraph-apply').click();
    assert.equal(document.getSelection().toString().replaceAll('\n', ''), 'irstSec');
    assert.equal(editor.firstElementChild.style.marginRight, '8.5pt', editor.firstElementChild.outerHTML);
    assert.ok(editor.firstElementChild.hasAttribute('data-minimum-spacing'));
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs.map(p => p.settings), [
        { ...first.settings, rightTwips: 170 }, { ...second.settings, rightTwips: 170 },
    ]);
    assert.deepEqual(saves[0].body.paragraphs.map(p => [p.lineRule, p.lineTwips]), [['atLeast', 525], ['atLeast', 525]]);

    byId('line-spacing').click();
    byId('paragraph-settings').click();
    byId('paragraph-reset').click();
    byId('paragraph-apply').click();
    assert.equal(editor.firstElementChild.style.marginTop, '6pt');
    assert.equal(editor.firstElementChild.style.marginLeft, '12pt');
    assert.equal(editor.firstElementChild.style.marginRight, '4pt');
    assert.equal(editor.firstElementChild.style.getPropertyValue('--word-minimum-line-height'), '16pt');
    assert.equal(editor.firstElementChild.hasAttribute('data-page-start'), true);
    await saveShortcut(fixture);
    assert.deepEqual(saves[1].body.paragraphs.map(p => [p.lineRule, p.settings]), [['inherit', {}], ['inherit', {}]]);

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(editor.firstElementChild.style.marginRight, '8.5pt');
    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    assert.equal(editor.firstElementChild.style.marginRight, '4pt');
});

test('indent buttons use each paragraph width and layout controls respect protected content and modes', async t => {
    const fixture = await openWord(t, { data: {
        ...reviewable, paragraphs: [...plain.paragraphs, { ...imported.paragraphs[1], source: 2 }, paragraph(3, [run('Third', 0)])],
        layout: { blocks: [{ paragraph: { left: 12 } }, { paragraph: { left: 6 } }, {}, {}] },
    } });
    const { editor, byId, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 1, textNode(fixture, editor, 'Second'), 3);
    byId('increase-indent').click();
    assert.deepEqual([...editor.querySelectorAll(':scope > p')].slice(0, 2).map(p => p.style.marginLeft), ['30pt', '24pt']);
    byId('decrease-indent').click();
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs.slice(0, 2).map(p => p.settings), [{ leftTwips: 240 }, { leftTwips: 120 }]);

    select(fixture, textNode(fixture, editor, 'First'), 2, textNode(fixture, editor, 'Third'), 3);
    for (const id of ['line-spacing', 'insert-page-break', 'increase-indent', 'decrease-indent', 'word-link', 'superscript', 'subscript']) {
        assert.equal(byId(id).disabled, true, id);
    }
    select(fixture, textNode(fixture, editor, 'First'), 2);
    for (const mode of ['viewing', 'suggesting']) {
        change(fixture, byId('review-mode'), mode);
        assert.equal(byId('insert-page-break').disabled, true);
        assert.equal(byId('increase-indent').disabled, true);
        for (const id of ['word-link', 'superscript', 'subscript']) assert.equal(byId(id).disabled, true);
        editor.dispatchEvent(new fixture.window.KeyboardEvent('keydown', { key: 'k', ctrlKey: true, bubbles: true }));
        assert.equal(byId('link-dialog').open, false);
    }
    press(fixture, editor, 'Enter', { ctrlKey: true });
    assertNoNode(editor.querySelector('[data-page-start]'));
});

test('Word preserves inherited, imported automatic, exact, and minimum spacing across save, undo and redo', async t => {
    const data = {
        ...plain,
        paragraphs: [
            { ...plain.paragraphs[0], lineSpacing: null, lineRule: null, lineTwips: null },
            { ...plain.paragraphs[1], lineSpacing: 1.75 },
            { ...paragraph(2, [run('Exact', 0)]), lineRule: 'exact', lineTwips: 485 },
            { ...paragraph(3, [run('Minimum', 0)]), lineRule: 'atLeast', lineTwips: 485 },
        ],
    };
    const fixture = await openWord(t, { data });
    const { byId, editor, saves, status } = fixture;
    const trigger = byId('line-spacing');
    const spacingValue = byId('spacing-value');
    const first = textNode(fixture, editor, 'First');
    const second = textNode(fixture, editor, 'Second');
    const exact = textNode(fixture, editor, 'Exact');
    const minimum = textNode(fixture, editor, 'Minimum');
    for (const [node, label, description] of [
        [first, '1.35 in browser', '1.35 in browser'],
        [second, '1.75', 'Imported line spacing, 1.75 lines'],
        [exact, 'Exactly 24.25 pt', 'Imported line spacing, exactly 24.25 pt'],
        [minimum, 'At least 24.25 pt', 'Imported line spacing, at least 24.25 pt'],
    ]) {
        select(fixture, node, 1);
        assert.equal(spacingValue.textContent, label);
        assert.equal(trigger.hasAttribute('data-inherited'), node === first);
        assert.equal(trigger.getAttribute('aria-description'), description);
        assert.equal(trigger.title, node === first ? 'Line spacing: ' + description : description);
        trigger.click();
        assertNoNode(spacingValue.closest('[hidden]'));
        assertSameNode(byId('spacing-options').querySelector('[aria-selected="true"]'), node === first ? byId('spacing-style') : null);
        press(fixture, trigger, 'Escape');
    }
    select(fixture, exact, 0, minimum, 7);
    assert.equal(spacingValue.textContent, 'Mixed');
    const heights = () => [...editor.children].map(block => block.style.lineHeight);
    assert.deepEqual(heights(), ['', '1.75', '24.25pt', '24.25pt']);

    await typeText(fixture, first, 5, '!');
    await saveShortcut(fixture);
    const spacing = save => save.body.paragraphs.map(({ lineSpacing, lineRule, lineTwips }) =>
        [lineSpacing, lineRule, lineTwips]);
    const direct = [
        [undefined, undefined, undefined], [1.75, undefined, undefined],
        [undefined, 'exact', 485], [undefined, 'atLeast', 485],
    ];
    assert.deepEqual(spacing(saves[0]), direct);

    select(fixture, textNode(fixture, editor, 'First!'), 0, textNode(fixture, editor, 'Minimum'), 7);
    trigger.click();
    byId('spacing-double').click();
    await saveShortcut(fixture);
    const double = Array.from({ length: 4 }, () => [2, undefined, undefined]);
    assert.deepEqual(spacing(saves[1]), double);
    assert.deepEqual(heights(), ['2', '2', '2', '2']);

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(status(), 'dirty');
    assert.deepEqual(heights(), ['', '1.75', '24.25pt', '24.25pt']);
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(spacing(saves[2]), [[undefined, 'inherit', undefined], ...direct.slice(1)]);

    press(fixture, editor, 'z', { ctrlKey: true, shiftKey: true });
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(spacing(saves[3]), double);
});

test('splitting a paragraph preserves its imported spacing in both paragraphs', async t => {
    const first = { ...plain.paragraphs[0], lineRule: 'exact', lineTwips: 485 };
    const fixture = await openWord(t, { data: { ...plain, paragraphs: [first, plain.paragraphs[1]] } });
    const { editor, saves } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 2);
    press(fixture, editor, 'Enter');
    await saveShortcut(fixture);
    assert.deepEqual(saves[0].body.paragraphs, [
        { ...first, runs: [run('Fi', 0)] },
        { ...paragraph(null, [run('rst', null)]), lineRule: 'exact', lineTwips: 485 },
        plain.paragraphs[1],
    ]);
});

test('undo uses the server spacing response when deciding whether to clear direct spacing', async t => {
    const fixture = await openWord(t, {
        data: plain,
        beforeSave: number => number === 1 ? Response.json({ ...plain, version: 'server-inherited' }) : undefined,
    });
    const { byId, editor, saves, status } = fixture;
    select(fixture, textNode(fixture, editor, 'First'), 1);
    byId('line-spacing').click();
    byId('spacing-double').click();
    await saveShortcut(fixture);
    assert.equal(saves[0].body.paragraphs[0].lineSpacing, 2);

    press(fixture, editor, 'z', { ctrlKey: true });
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.equal(saves[1].body.version, 'server-inherited');
    assert.deepEqual(saves[1].body.paragraphs, plain.paragraphs);
});

test('a toolbar popup defers peer refresh and the refreshed selection reports the new formatting', async t => {
    const fresh = {
        ...collaborative, version: 'peer-formatting',
        paragraphs: [{ ...paragraph(0, [run('First', 0, { highlight: 'cyan' })]), lineSpacing: 1.5 }, plain.paragraphs[1]],
    };
    const fixture = await openWord(t, { data: collaborative, fresh });
    const { editor, byId, document, reads, status } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 1, first, 4);
    const trigger = byId('text-highlight');
    trigger.click();
    await fixture.advance(5000, fresh.version);
    assert.equal(reads.length, 1);
    assert.equal(byId('highlight-options').hidden, false);
    press(fixture, trigger, 'Escape');
    press(fixture, trigger, 'Escape');
    assertSameNode(document.activeElement, editor);
    await fixture.advance(5000, fresh.version);
    assert.equal(reads.length, 2);
    assert.equal(status(), 'saved');
    assert.equal(document.getSelection().toString(), 'irs');
    assert.equal(trigger.dataset.value, 'cyan');
    assert.equal(byId('spacing-value').textContent, '1.5');
});

test('Word autosaves the composed text after composition ends', async t => {
    const fixture = await openWord(t, { data: collaborative });
    const { editor, window, byId, saves } = fixture;
    const first = textNode(fixture, editor, 'First');
    select(fixture, first, 5);
    editor.dispatchEvent(new window.CompositionEvent('compositionstart', { bubbles: true }));
    await typeText(fixture, first, 5, '語', { isComposing: true });
    hidePage(fixture);
    await fixture.advance(1500);
    assert.equal(saves.length, 0);
    editor.dispatchEvent(new window.CompositionEvent('compositionend', { bubbles: true, data: '語' }));
    await fixture.advance(1500);
    assert.equal(saves.length, 1);
    assert.equal(saves[0].body.paragraphs[0].runs[0].text, 'First語');
    assert.equal(byId('save-status').textContent, 'Autosaved');
});

test('Back waits for an autosave and saves newer edits before returning to the opener', async t => {
    const referrer = 'https://cellbridge.test/custom/folder?sort=recent';
    const pending = Promise.withResolvers();
    const fixture = await openWord(t, { data: plain, referrer, beforeSave: () => pending.promise });
    const { editor, document, window, byId, saves, status } = fixture;
    const back = document.querySelector('.library-link');
    assert.equal(back.href, referrer);
    const visited = [];
    window.navigation = {
        currentEntry: { index: 1 },
        entries: () => [{ url: referrer, index: 0, key: 'folder' }],
        traverseTo(key) {
            visited.push(key);
            return { committed: Promise.resolve() };
        },
    };
    await typeText(fixture, textNode(fixture, editor, 'First'), 5, '!');
    hidePage(fixture);
    await setImmediate();
    assert.equal(status(), 'saving');
    await typeText(fixture, textNode(fixture, editor, 'Second'), 6, '?');
    back.click();
    await setImmediate();
    assert.equal(saves.length, 1);
    assert.deepEqual(visited, []);
    pending.resolve();
    await setImmediate();
    assert.equal(saves.length, 2);
    assert.equal(saves[1].body.paragraphs[1].runs[0].text, 'Second?');
    assert.equal(saves[1].body.version, 'revision-2');
    assert.equal(saves[1].token, 'token-2');
    assert.equal(byId('save-status').textContent, 'Saved');
    assert.deepEqual(visited, ['folder']);
});

test('ordinary imported text is editable and retains its font, size, color and source run', async t => {
    const fixture = await openWord(t);
    const { editor, byId, saves, status } = fixture;
    const [ordinary, protectedBlock, next] = editor.children;
    assert.equal(editor.getAttribute('contenteditable'), 'true');
    assert.equal(ordinary.hasAttribute('data-protected'), false);
    assert.equal(next.hasAttribute('data-protected'), false);
    assert.equal(protectedBlock.getAttribute('contenteditable'), 'false');
    assert.equal(protectedBlock.textContent, 'Preserved table cell');
    assertNoNode(byId('protected-note'));
    assert.ok(protectedBlock.title);

    const text = textNode(fixture, ordinary, 'Alpha');
    assert.equal(text.parentElement.closest('[style*="font-family"]').style.fontFamily.replaceAll('"', ''), 'Calibri');
    assert.equal(text.parentElement.closest('[style*="font-size"]').style.fontSize, '14pt');
    assert.equal(text.parentElement.closest('[style*="color"]').style.color, 'rgb(49, 91, 135)');

    await typeText(fixture, text, 2, '!');
    assert.equal(ordinary.textContent, 'Al!pha Omega');
    assert.equal(status(), 'dirty');
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.equal(saves.length, 1);
    assert.deepEqual(saves[0], {
        token: imported.csrfToken,
        body: {
            version: imported.version,
            paragraphs: [
                paragraph(0, [run('Al!pha', 0, typography), run(' Omega', 1)]),
                ...imported.paragraphs.slice(1),
            ],
        },
    });
});

test('phone header keeps the same controls and document and navigation stays in the workspace', async t => {
    const data = {
        ...imported,
        paragraphs: [{ ...paragraph(0, [run('Heading', 0)]), style: 'heading1' }, ...imported.paragraphs.slice(1)],
    };
    const fixture = await openWord(t, { data });
    const { editor, byId, document, resizeEditor } = fixture;
    const outline = byId('outline');
    const headingButton = byId('outline-items').querySelector('button');
    const mode = byId('review-mode');
    const modeRow = mode.parentElement;
    const comment = byId('add-comment');
    const review = byId('review-toggle');

    mode.focus();
    resizeEditor(390);
    assertSameNode(document.activeElement, mode);
    assertSameNode(outline.parentElement, byId('workspace'));
    assert.equal(outline.hidden, true);
    assertSameNode(mode.parentElement, modeRow);
    assert.ok(modeRow.contains(comment));
    assert.ok(modeRow.contains(review));
    for (const value of ['suggesting', 'viewing']) {
        change(fixture, mode, value);
        await setImmediate();
        assert.equal(document.body.dataset.mode, value);
        assertNoNode(byId('style-normal').closest('[hidden]'));
        assert.equal(byId('style-normal').disabled, true);
        assert.equal(byId('word-insert-table').disabled, true);
        assertNoNode(byId('zoom').closest('[hidden]'));
        assertSameNode(byId('print').closest('[hidden]'), byId('editor-file-menu'));
        assert.equal(comment.disabled, value === 'viewing');
    }
    change(fixture, mode, 'editing');
    assert.equal(byId('style-normal').disabled, false);
    assert.equal(byId('word-insert-table').disabled, false);

    byId('editor-tab-view').click();
    byId('word-outline').click();
    assert.equal(outline.hidden, false);
    headingButton.focus();
    press(fixture, headingButton, 'Escape');
    assertSameNode(document.activeElement, editor);
    assert.equal(outline.hidden, true);
    byId('editor-tab-view').click();
    byId('word-outline').click();
    assert.equal(outline.hidden, false);
    const heading = editor.querySelector('h1');
    let scrolled = false;
    heading.scrollIntoView = () => { scrolled = true; };
    headingButton.click();
    assert.equal(outline.hidden, true);
    assert.equal(scrolled, true);
    assertSameNode(document.getSelection().anchorNode.parentElement.closest('h1'), heading);

    resizeEditor(1440);
    assertSameNode(outline.parentElement, byId('workspace'));
    assert.equal(outline.hidden, false);
    assertSameNode(byId('outline-items').querySelector('button'), headingButton);
    assertSameNode(document.activeElement, editor);
    assertSameNode(document.querySelector('.masthead #review-mode'), mode);
});

test('ordinary typing updates the word count and outline without scanning all blocks', async t => {
    const data = {
        ...imported,
        revisions: [revision('typing-review', 1, 'insert', 'Preserved', 0)],
        paragraphs: [
            paragraph(0, [run('Body', 0)]),
            imported.paragraphs[1],
            { ...paragraph(2, [run('Heading', 0)]), style: 'heading1' },
            { ...paragraph(3, [run('One', 0)]), list: 'ordered' },
            { ...paragraph(4, [run('Two', 0)]), list: 'ordered' },
        ],
    };
    const fixture = await openWord(t, { data });
    const { editor, byId, document, saves, status } = fixture;
    const [body, protectedBlock, heading, one, two] = editor.children;
    const reviewMark = protectedBlock.querySelector('.revision-insert');
    assert.equal(reviewMark.textContent, 'Preserved');
    const outline = byId('outline-items').querySelector('button');
    let scrolled = false;
    heading.scrollIntoView = () => { scrolled = true; };

    // Observe top-level model walks and comparisons without timing the DOM.
    const model = Object.getPrototypeOf(editor.pmViewDesc.node);
    const { forEach, eq } = model;
    let walks = 0;
    let comparisons = 0;
    const walk = t.mock.method(model, 'forEach', function (visit) {
        if (this.type.name === 'doc') walks++;
        return forEach.call(this, visit);
    });
    const compare = t.mock.method(model, 'eq', function (other) {
        if (this.type.name === 'doc' && this !== other) comparisons++;
        return eq.call(this, other);
    });
    select(fixture, textNode(fixture, heading, 'Heading'), 2);
    await setImmediate();
    assert.equal(walks, 0);
    assert.equal(byId('word-count').value, '7 words');

    // Typing across a formatting boundary requires the guard to normalize the run origins.
    const text = textNode(fixture, body, 'Body');
    select(fixture, text, 4);
    await setImmediate();
    document.querySelector('[data-mark="bold"]').click();
    await typeText(fixture, text, 4, ' new words');
    assert.equal(body.textContent, 'Body new words');
    assert.equal(body.querySelector('strong').textContent, ' new words');
    assert.equal(walks, 0);
    assert.equal(comparisons, 1);
    walk.mock.restore();
    compare.mock.restore();
    assert.equal(status(), 'dirty');
    assert.equal(byId('word-count').value, '9 words');
    assertSameNode(byId('outline-items').querySelector('button'), outline);
    assertSameNode(editor.children[1], protectedBlock);
    assertSameNode(protectedBlock.querySelector('.revision-insert'), reviewMark);
    assert.equal(one.dataset.marker, '1.');
    assert.equal(two.dataset.marker, '2.');
    outline.click();
    assert.equal(scrolled, true);
    assertSameNode(document.getSelection().anchorNode.parentElement.closest('h1'), heading);

    press(fixture, editor, 'z', { ctrlKey: true });
    assert.equal(byId('word-count').value, '7 words');
    assert.equal(status(), 'saved');
    press(fixture, editor, 'y', { ctrlKey: true });
    assert.equal(byId('word-count').value, '9 words');
    assert.equal(status(), 'dirty');
    await saveShortcut(fixture);
    assert.equal(status(), 'saved');
    assert.deepEqual(saves[0].body.paragraphs[0], paragraph(0, [
        run('Body', 0), run(' new words', 0, { bold: true }),
    ]));

    await typeText(fixture, textNode(fixture, heading, 'Heading'), 7, ' changed');
    assert.equal(outline.textContent, 'Heading changed');
    assertSameNode(byId('outline-items').querySelector('button'), outline);
    assert.equal(byId('word-count').value, '10 words');

    select(fixture, body, body.childNodes.length);
    press(fixture, editor, 'Enter');
    assertSameNode(editor.children[3], heading);
    assertSameNode(byId('outline-items').querySelector('button'), outline);
    scrolled = false;
    outline.click();
    assert.equal(scrolled, true);
    assertSameNode(document.getSelection().anchorNode.parentElement.closest('h1'), heading);
});
