import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [html, session, { outputFiles: [script] }] = await Promise.all([
    readFile(new URL('Word.html', assets), 'utf8'),
    readAsset('editor-session.js'),
    build({ entryPoints: [fileURLToPath(new URL('word.js', assets))], bundle: true, format: 'iife', write: false }),
]);

const run = text => ({ text, sourceRun: 0 });
const paragraph = (source, text, readOnly = false) => ({
    source, readOnly, style: 'normal', align: 'left', runs: [run(text)],
});
const cellParagraph = (tableParagraph, text, canEditText = true) => ({
    tableParagraph, canEditText, offset: 0, style: 'normal', runs: [run(text)],
});
const cell = (...paragraphs) => ({ paragraphs, colSpan: 1, rowSpan: 1 });

async function openWord(t, { trailing = true, save, rich = false } = {}) {
    const multiline = cellParagraph(1, 'First line\nSecond line');
    multiline.canEditRuns = rich;
    const outer = cell(cellParagraph(0, 'Outer before'), cellParagraph(4, 'Outer after'));
    outer.nestedTables = [{ beforeParagraph: 1, table: {
        tableIndex: 1, canEditStructure: true, columns: [1000, 1000, 1000],
        rows: [{ cells: [cell(multiline, cellParagraph(2, 'Same cell')), cell({ ...cellParagraph(3, 'Protected', false), canEditRuns: true }),
            cell(cellParagraph(5, 'Nested last'))] }],
    } }];
    const table = { width: { value: 75, unit: 'percent' }, canEditStructure: true, columns: [4000, 1500],
        rows: [{ cells: [outer, cell(cellParagraph(6, 'Outer last'))] }] };
    const paragraphs = [paragraph(0, 'Above the table'), paragraph(1, 'Table text', true)];
    if (trailing) paragraphs.push(paragraph(2, 'Below the table'));
    const revision = { name: 'Nested table.docx', canEdit: true, csrfToken: 'token', version: 'v1', paragraphs,
        layout: { blocks: [{}, { table }, {}] } };
    const { window } = new JSDOM(html.replaceAll('{{apiUrl}}', '/word'), {
        url: 'https://cellbridge.test/edit', runScripts: 'outside-only',
    });
    closeAfterTest(t, window);
    const { document } = window;
    const byId = id => document.getElementById(id);
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.ResizeObserver = class { observe() {} };
    window.TextEncoder = TextEncoder;
    window.scrollBy = () => {};
    const rect = line => new window.DOMRect(0, line * 20, 40, 16);
    // Simulate narrow text that wraps at six characters. jsdom has no layout.
    const lineAt = (offset, text) => text.startsWith('Above') || text.startsWith('Below') || text.startsWith('Wrapped')
        ? Math.floor(offset / 6) : 0;
    window.Range.prototype.getClientRects = function () {
        const text = this.startContainer.textContent;
        const first = lineAt(this.startOffset, text);
        const last = lineAt(Math.max(this.startOffset, this.endOffset - 1), text);
        if (this.collapsed && first > 0 && this.startOffset % 6 === 0 && text.startsWith('Wrapped'))
            return [rect(first - 1), rect(first)];
        return Array.from({ length: last - first + 1 }, (_, index) => rect(first + index));
    };
    window.Range.prototype.getBoundingClientRect = function () { return this.getClientRects()[0]; };
    window.Element.prototype.getClientRects = function () {
        return Array.from({ length: lineAt(Math.max(0, this.textContent.length - 1), this.textContent) + 1 },
            (_, index) => rect(index));
    };
    const requests = [];
    window.fetch = async (_, options) => {
        if (!options.method) return Response.json(revision);
        const body = JSON.parse(options.body);
        requests.push(body);
        return save(body, revision, multiline);
    };
    window.eval(session);
    window.eval(script.text);
    await setImmediate();
    const editor = document.querySelector('.ProseMirror');
    assert.ok(editor, byId('notice-text').textContent);
    const input = byId('word-cell-text');
    Object.defineProperty(input, 'clientWidth', { value: 60 });
    input.style.padding = '4px';
    const form = byId('word-cell-edit');
    const press = (key, options = {}) => !document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', {
        key, bubbles: true, cancelable: true, ...options,
    }));
    const placeCaret = (position, offset, end = offset) => {
        editor.focus();
        const block = editor.children[position];
        const walker = document.createTreeWalker(block, window.NodeFilter.SHOW_TEXT);
        const text = walker.nextNode();
        document.getSelection().setBaseAndExtent(text, offset, text, end);
        document.dispatchEvent(new window.Event('selectionchange'));
    };
    const editing = (ordinal, offset = 0) => {
        assert.equal(form.hidden, false);
        assert.equal(form.previousElementSibling.dataset.tableParagraph, String(ordinal));
        assertSameNode(document.activeElement, input);
        assert.deepEqual([input.selectionStart, input.selectionEnd], [offset, offset]);
        assert.equal(byId('object-dialog').open, false);
    };
    return { document, editor, input, form, requests, press, placeCaret, editing, window };
}

test('arrows cross table boundaries and visit nested paragraphs in both directions', async t => {
    const { document, editor, input, form, requests, press, placeCaret, editing } = await openWord(t);
    assert.equal(editor.querySelector('.word-table').style.width, '75%');
    placeCaret(0, 3);
    assert.equal(press('ArrowDown'), false);
    placeCaret(0, 13, 14);
    assert.equal(press('ArrowDown'), false);
    placeCaret(0, 13);
    for (const modifier of [{ shiftKey: true }, { ctrlKey: true }, { altKey: true }, { metaKey: true },
        { isComposing: true }, { keyCode: 229 }]) press('ArrowDown', modifier);
    assert.equal(form.hidden, true);
    assert.equal(press('ArrowDown'), true);
    editing(0);
    press('ArrowDown');
    editing(1);
    assert.equal(press('ArrowDown'), false, 'An explicit second line remains native');
    input.setSelectionRange(13, 14);
    assert.equal(press('ArrowDown'), false, 'A text selection remains native');
    input.setSelectionRange(13, 13);
    assert.equal(press('ArrowDown', { shiftKey: true }), false);
    assert.equal(press('ArrowDown', { isComposing: true }), false);
    press('ArrowDown');
    editing(2);
    press('ArrowDown');
    editing(5);
    press('ArrowDown');
    editing(4);
    press('ArrowDown');
    editing(6);
    press('ArrowDown');
    assert.equal(form.hidden, true);
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().anchorNode.textContent, 'Below the table');
    assert.equal(document.getSelection().anchorOffset, 0);

    placeCaret(2, 8);
    assert.equal(press('ArrowUp'), false);
    placeCaret(2, 3);
    press('ArrowUp');
    editing(6, 'Outer last'.length);
    press('ArrowUp');
    editing(4, 'Outer after'.length);
    press('ArrowUp');
    editing(5, 'Nested last'.length);
    press('ArrowUp');
    editing(2, 'Same cell'.length);
    press('ArrowUp');
    editing(1, 'First line\nSecond line'.length);
    assert.equal(press('ArrowUp'), false, 'An explicit first line remains native');
    input.setSelectionRange(2, 2);
    press('ArrowUp');
    editing(0, 'Outer before'.length);
    press('ArrowUp');
    assert.equal(form.hidden, true);
    assertSameNode(document.activeElement, editor);
    assert.equal(document.getSelection().anchorNode.textContent, 'Above the table');
    assert.equal(document.getSelection().anchorOffset, 'Above the table'.length);
    assert.equal(requests.length, 0);
});

test('soft wraps stay native and a failed arrow save keeps the cell draft', async t => {
    const { input, window, press, placeCaret, editing, requests } = await openWord(t, {
        save(body, revision, multiline) {
            if (requests.length === 1) return Response.json({ error: 'Busy' }, { status: 423 });
            multiline.runs = [run(body.objectEdit.text)];
            return Response.json({ ...revision, version: 'v2' });
        },
    });
    placeCaret(0, 13);
    press('ArrowDown');
    press('ArrowDown');
    input.value = 'Wrapped text now';
    input.dispatchEvent(new window.Event('input', { bubbles: true }));
    input.setSelectionRange(6, 6);
    assert.equal(press('ArrowDown'), false);
    assert.equal(press('ArrowUp'), false);
    assert.equal(requests.length, 0);
    input.setSelectionRange(12, 12);
    assert.equal(press('ArrowDown'), true);
    await setImmediate();
    editing(1, 12);
    assert.equal(input.value, 'Wrapped text now');
    assert.deepEqual(requests[0].objectEdit, { source: 1, tableParagraph: 1, text: input.value });
    assert.equal(press('ArrowDown'), true);
    await setImmediate();
    editing(2);
    assert.equal(requests.length, 2);
});

test('leaving a final table closes the cell editor and keeps a keyboard return path', async t => {
    const { document, editor, form, press, editing, requests } = await openWord(t, { trailing: false });
    const last = editor.querySelector('[data-table-paragraph="6"]');
    last.focus();
    press('Enter');
    document.activeElement.setSelectionRange(4, 4);
    assert.equal(press('ArrowDown'), true);
    assert.equal(form.hidden, true);
    assertSameNode(document.activeElement, last);
    assert.equal(press('ArrowDown'), false);
    assert.equal(press('ArrowUp'), true);
    editing(6, 'Outer last'.length);
    assert.equal(editor.children.length, 2);
    assert.equal(requests.length, 0);
});

test('Enter at the document end starts an undoable paragraph outside the last table', async t => {
    const { document, editor, input, press, requests } = await openWord(t, { trailing: false });
    const table = editor.lastElementChild;
    const last = table.querySelector('[data-table-paragraph="6"]');
    last.focus();
    press('Enter');
    input.setSelectionRange(input.value.length, input.value.length);
    press('ArrowDown');
    const hint = document.getElementById('word-table-edge');
    assert.match(hint.textContent, /Enter.*below/);
    assert.equal(editor.children.length, 2);
    press('Enter');
    assertSameNode(document.activeElement, editor);
    assert.equal(editor.children.length, 3);
    assert.equal(editor.lastElementChild.tagName, 'P');
    assertSameNode(document.getSelection().anchorNode, editor.lastElementChild);
    assert.equal(hint.textContent, '');
    press('z', { ctrlKey: true });
    assert.equal(editor.children.length, 2);
    assertSameNode(editor.lastElementChild, table);
    assert.equal(requests.length, 0);
});

test('rich table arrows respect soft breaks and protected neighbors, then return to plain cells', async t => {
    const { document, editor, press, placeCaret, editing, requests } = await openWord(t, { rich: true });
    const check = offset => {
        const rich = document.getElementById('word-cell-rich');
        assertSameNode(document.activeElement, rich);
        assert.equal(document.getSelection().anchorOffset, offset);
        assert.equal(document.getSelection().isCollapsed, true);
        assert.equal(document.querySelectorAll('[aria-label="Paragraph text"]').length, 1);
    };
    placeCaret(0, 13);
    press('ArrowDown');
    editing(0);
    press('ArrowDown');
    check(0);
    assert.equal(press('ArrowDown'), false);
    assert.ok(press('ArrowUp'));
    editing(0, 'Outer before'.length);
    press('ArrowDown');
    press('Tab');
    assert.equal(document.activeElement.value, 'Nested last');
    document.activeElement.setSelectionRange(0, 0);
    assertNoNode(editor.querySelector('[data-table-paragraph="3"]'));
    press('ArrowUp');
    editing(2, 'Same cell'.length);
    press('ArrowUp');
    check('First line\nSecond line'.length);
    assert.equal(press('ArrowUp'), false);
    assert.ok(press('ArrowDown'));
    editing(2);
    assert.equal(requests.length, 0);
});
