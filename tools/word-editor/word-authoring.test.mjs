import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const markup = (await readFile(new URL('Word.html', assets), 'utf8'))
    .replaceAll('{{apiUrl}}', '/word')
    .replaceAll('{{libraryUrl}}', '/library');
const sessionScript = await readFile(new URL('editor-session.js', assets), 'utf8');
const { outputFiles: [script] } = await build({
    entryPoints: [fileURLToPath(new URL('word.js', assets))],
    bundle: true,
    format: 'iife',
    write: false,
});

const run = text => ({ text, sourceRun: 0 });
const paragraph = (source, text, readOnly = false) => ({
    source, runs: [run(text)], style: 'normal', align: 'left', readOnly,
});
const cell = (text, tableParagraph, rowSpan = 1, colSpan = 1) => ({
    rowSpan, colSpan, paragraphs: [{
        style: 'normal', align: 'left', offset: 0, tableParagraph, runs: [run(text)], canEditText: true,
    }],
});
const table = {
    canEditStructure: true, columns: [1200, 1440, 1440], rows: [
        { cells: [cell('Merged', 0, 2, 2), cell('Top right', 1)] },
        { heightTwips: 600, cells: [cell('Bottom right', 2)] },
    ],
};

async function openWord(t, { canEdit = true, canEditStructure = true, initialTable = table, respond } = {}) {
    const { window } = new JSDOM(markup, { url: 'https://cellbridge.test/edit', runScripts: 'outside-only' });
    t.after(() => window.close());
    const { document } = window;
    const byId = id => document.getElementById(id);
    const requests = [];
    let revision = {
        name: 'Authoring.docx', canEdit, csrfToken: 'token-1', version: 'v1',
        paragraphs: [paragraph(0, 'First'), paragraph(1, 'Merged Top right Bottom right', true), paragraph(2, 'Last')],
        layout: {
            page: { width: 600, height: 800, top: 50, right: 50, bottom: 50, left: 50 },
            blocks: [{}, { table: { ...initialTable, canEditStructure } }, {}],
        },
    };
    window.matchMedia = () => ({ matches: false });
    window.ResizeObserver = class { observe() {} };
    window.HTMLDialogElement.prototype.showModal ??= function () { this.open = true; };
    window.HTMLDialogElement.prototype.close ??= function () { this.open = false; };
    window.TextEncoder = TextEncoder;
    window.Range.prototype.getBoundingClientRect = () => new window.DOMRect();
    window.Range.prototype.getClientRects = () => [];
    window.Image = class {
        naturalWidth = 1000;
        naturalHeight = 500;
        set src(_) { this.onload(); }
    };
    window.fetch = async (url, options) => {
        assert.equal(url, '/word');
        if (!options.method) return Response.json(revision);
        const body = JSON.parse(options.body);
        requests.push({ ...body, token: options.headers['X-CellBridge-CSRF'] });
        const response = respond?.(body, revision);
        if (response instanceof Response) return response;
        revision = { ...revision, ...response, version: `v${requests.length + 1}`, csrfToken: `token-${requests.length + 1}` };
        return Response.json(revision);
    };
    window.eval(sessionScript);
    window.eval(script.text);
    await setImmediate();
    const editor = document.querySelector('.ProseMirror');
    assert.ok(editor, byId('notice-text').textContent);
    return {
        window, document, byId, editor, requests,
        click: id => byId(id).click(),
        async submit() {
            byId('object-form').dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true }));
            await setImmediate();
        },
        input(id, value, type = 'input') {
            byId(id).value = value;
            byId(id).dispatchEvent(new window.Event(type, { bubbles: true }));
        },
        selectCell(row, column) {
            const cell = editor.querySelector(`[data-word-cell][data-row="${row}"][data-column="${column}"]`);
            assert.ok(cell, `Missing logical cell ${row}, ${column}`);
            cell.click();
            return cell;
        },
        chooseFile(bytes, type = 'image/png') {
            const input = byId('word-picture-file');
            Object.defineProperty(input, 'files', {
                configurable: true, value: [new window.File([bytes], 'image', { type })],
            });
            input.dispatchEvent(new window.Event('change', { bubbles: true }));
        },
    };
}

test('table insertion flushes pending text and uses the returned revision and source', async t => {
    const word = await openWord(t, { respond(body, revision) {
        if (body.paragraphs) {
            const { paragraphs } = body;
            const blocks = paragraphs.map(({ source }) => revision.layout.blocks[source] ?? {});
            return { paragraphs: paragraphs.map((item, source) => ({ ...item, source })), layout: { ...revision.layout, blocks } };
        }
        return {
            paragraphs: [
                ...revision.paragraphs.slice(0, 2),
                paragraph(2, 'Inserted table', true),
                ...revision.paragraphs.slice(2).map(item => ({ ...item, source: item.source + 1 })),
            ],
            layout: { ...revision.layout, blocks: [{}, {}, { table }, { table }, {}] },
        };
    } });
    const { editor, window, document, requests } = word;
    editor.focus();
    const walker = document.createTreeWalker(editor, window.NodeFilter.SHOW_TEXT);
    while (walker.nextNode() && walker.currentNode.data !== 'First') {}
    const first = walker.currentNode;
    document.getSelection().setBaseAndExtent(first, 2, first, 2);
    document.dispatchEvent(new window.Event('selectionchange'));
    editor.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    await setImmediate();
    assert.equal(word.byId('save-status').dataset.state, 'dirty');
    word.click('word-insert-table');
    word.input('word-table-rows', '2');
    word.input('word-table-columns', '4');
    await word.submit();
    assert.equal(requests.length, 2, word.byId('object-error').textContent);
    assert.deepEqual(requests[0].paragraphs.slice(0, 2).map(p => p.runs.map(r => r.text).join('')), ['Fi', 'rst']);
    assert.deepEqual(requests[1], { version: 'v2', token: 'token-2',
        tableEdit: { kind: 'insert', source: 1, rows: 2, columns: 4 } });
    assert.equal(word.byId('object-dialog').open, false);
    assert.match(editor.textContent, /^First/);
    assert.equal(editor.querySelectorAll('.word-table').length, 2);
});

test('table layout posts logical cells and insertion boundaries across merged cells', async t => {
    const word = await openWord(t);
    const actions = [
        [1, 2, 'rowAfter', {}, { kind: 'insertRow', row: 2, column: 2 }],
        [1, 2, 'rowBefore', {}, { kind: 'insertRow', row: 1, column: 2 }],
        [0, 0, 'columnAfter', {}, { kind: 'insertColumn', row: 0, column: 2 }],
        [1, 2, 'columnBefore', {}, { kind: 'insertColumn', row: 1, column: 2 }],
        [1, 2, 'columnAfter', {}, { kind: 'insertColumn', row: 1, column: 3 }],
        [1, 2, 'deleteRow', {}, { kind: 'deleteRow', row: 1, column: 2 }],
        [1, 2, 'deleteColumn', {}, { kind: 'deleteColumn', row: 1, column: 2 }],
        [0, 2, 'merge', {}, { kind: 'merge', row: 0, column: 2, rows: 2, columns: 1 }],
        [0, 0, 'split', {}, { kind: 'split', row: 0, column: 0 }],
        [1, 2, 'rowHeight', { size: '40.5' }, { kind: 'rowHeight', row: 1, column: 2, size: 40.5 }],
        [1, 2, 'columnWidth', { size: '85' }, { kind: 'columnWidth', row: 1, column: 2, size: 85 }],
        [1, 2, 'fill', { color: '#bada55' }, { kind: 'fill', row: 1, column: 2, color: '#BADA55' }],
        [1, 2, 'border', { color: '#123abc' }, { kind: 'border', row: 1, column: 2, color: '#123ABC' }],
        [1, 2, 'deleteTable', {}, { kind: 'deleteTable', row: 1, column: 2 }],
    ];
    for (const [index, [row, column, action, fields, expected]] of actions.entries()) {
        word.selectCell(row, column);
        word.click('word-table-layout');
        assert.equal(word.byId('word-table-context').textContent, `Row ${row + 1}, column ${column + 1}`);
        word.input('word-table-action', action, 'change');
        if (action === 'rowHeight') assert.equal(word.byId('word-table-size').value, '30');
        for (const [field, value] of Object.entries(fields)) word.input(`word-table-${field}`, value);
        await word.submit();
        assert.deepEqual(word.requests[index], {
            version: `v${index + 1}`, token: `token-${index + 1}`, tableEdit: { ...expected, source: 1 },
        }, action);
    }
});

test('keyboard access reaches table layout from the cell text dialog and a conflict blocks writes', async t => {
    const word = await openWord(t, { respond: () => Response.json({}, { status: 409 }) });
    const { window, editor, byId, requests } = word;
    const text = editor.querySelector('[data-table-paragraph="2"]');
    text.focus();
    text.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    assert.equal(byId('object-title').textContent, 'Edit table text');
    word.click('word-object-table-layout');
    assert.equal(byId('word-table-context').textContent, 'Row 2, column 3');
    word.input('word-table-action', 'deleteRow', 'change');
    await word.submit();
    assert.equal(byId('object-dialog').open, true);
    assert.match(byId('object-error').textContent, /Reopen the document/);
    assert.equal(byId('object-apply').disabled, true);
    word.click('object-cancel');
    assert.equal(byId('word-insert-table').disabled, true);
    assert.equal(requests.length, 1);
    assert.match(editor.textContent, /Bottom right/);
});

test('nested table text and layout target the child when both tables have the same cell coordinates', async t => {
    const inner = { tableIndex: 1, canEditStructure: true, canInsertNestedTable: true,
        columns: [1200], rows: [{ cells: [cell('Inner', 1)] }] };
    const outerCell = cell('Outer before', 0);
    outerCell.paragraphs.push(...cell('Outer after', 2).paragraphs);
    outerCell.nestedTables = [{ beforeParagraph: 1, table: inner }];
    const initialTable = { columns: [2400], rows: [{ cells: [outerCell] }] };
    const word = await openWord(t, { initialTable, respond(body) {
        if (body.objectEdit) inner.rows[0].cells[0] = cell(body.objectEdit.text, 1);
    } });
    const { editor, byId, requests } = word;
    const outer = editor.querySelector('[data-word-cell][data-table-index="0"]');
    assert.deepEqual([...outer.children].map(element => element.tagName), ['P', 'TABLE', 'P']);
    outer.click();
    word.click('word-table-layout');
    assert.equal(byId('word-table-action').querySelector('[value="deleteTable"]').disabled, true);
    word.click('object-cancel');

    editor.querySelector('[data-table-paragraph="1"]').click();
    assert.equal(byId('object-text').value, 'Inner');
    word.input('object-text', 'Changed');
    await word.submit();
    assert.deepEqual(requests[0], { version: 'v1', token: 'token-1',
        objectEdit: { source: 1, tableParagraph: 1, text: 'Changed' } });
    assert.equal(editor.querySelector('[data-table-paragraph="1"]').textContent, 'Changed');

    editor.querySelector('[data-word-cell][data-table-index="1"]').click();
    word.click('word-table-layout');
    assert.equal(byId('word-table-context').textContent, 'Nested table, row 1, column 1');
    assert.equal(byId('word-table-action').querySelector('[value="deleteTable"]').disabled, false);
    word.input('word-table-action', 'insertNested', 'change');
    word.input('word-table-rows', '2');
    word.input('word-table-columns', '1');
    await word.submit();
    assert.deepEqual(requests[1], { version: 'v2', token: 'token-2',
        tableEdit: { source: 1, tableIndex: 1, kind: 'insertNested', row: 0, column: 0, rows: 2, columns: 1 } });

    editor.querySelector('[data-word-cell][data-table-index="1"]').click();
    word.click('word-table-layout');
    word.input('word-table-action', 'cellPadding', 'change');
    assert.equal(byId('word-table-size-label').textContent, 'Cell padding (pt)');
    word.input('word-table-size', '0');
    await word.submit();
    assert.deepEqual(requests[2], { version: 'v3', token: 'token-3',
        tableEdit: { source: 1, tableIndex: 1, kind: 'cellPadding', row: 0, column: 0, size: 0 } });
});

test('selecting a read-only nested cell clears parent layout selection', async t => {
    const outerCell = cell('Outside', 0);
    outerCell.nestedTables = [{ beforeParagraph: 1, table: { tableIndex: 1, columns: [1200],
        rows: [{ cells: [cell('Read only layout', 1)] }] } }];
    const word = await openWord(t, { initialTable: { columns: [2400], rows: [{ cells: [outerCell] }] } });
    word.selectCell(0, 0);
    assert.equal(word.byId('word-table-layout').disabled, false);
    word.editor.querySelector('td td').click();
    assert.equal(word.byId('word-table-layout').disabled, true);
});

test('picture upload sends raw base64, alternative text and dimensions fitted to the page', async t => {
    const word = await openWord(t);
    const { byId } = word;
    word.selectCell(1, 2);
    word.click('word-insert-picture');
    const data = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9WlGq6sAAAAASUVORK5CYII=';
    word.chooseFile(Buffer.from(data, 'base64'));
    for (let attempt = 0; attempt < 8 && byId('word-picture-preview').hidden; attempt++) await setImmediate();
    assert.equal(byId('word-picture-preview').hidden, false, byId('object-error').textContent);
    assert.equal(byId('word-picture-size').textContent, '500 × 250 pt');
    word.input('word-picture-alt', 'A diagram');
    await word.submit();
    assert.deepEqual(word.requests, [{
        version: 'v1', token: 'token-1',
        pictureInsert: { source: 1, data, alt: 'A diagram', width: 500, height: 250 },
    }]);
});

test('unsupported and over-limit files cannot be submitted', async t => {
    const word = await openWord(t);
    word.click('word-insert-picture');
    word.chooseFile(new Uint8Array(1_500_000));
    assert.match(word.byId('object-error').textContent, /under 1.4 MiB/);
    word.chooseFile('Invalid image');
    for (let attempt = 0; attempt < 8 && !word.byId('object-error').textContent; attempt++) await setImmediate();
    assert.match(word.byId('object-error').textContent, /Choose a PNG or JPEG picture/);
    await word.submit();
    assert.equal(word.requests.length, 0);
});

test('read-only documents and protected structures expose no structural editing controls', async t => {
    const readOnly = await openWord(t, { canEdit: false });
    assert.equal(readOnly.byId('word-insert-picture').disabled, true);
    assert.equal(readOnly.byId('word-insert-table').disabled, true);
    assert.equal(readOnly.editor.querySelector('[data-word-cell]'), null);
    const protectedTable = await openWord(t, { canEditStructure: false });
    assert.equal(protectedTable.byId('word-table-layout').disabled, true);
    protectedTable.editor.querySelector('[data-object-edit="text"]').click();
    assert.equal(protectedTable.byId('word-object-table-layout').hidden, true);
});

test('switching out of Editing disables authoring and returning restores cell text and layout tools', async t => {
    const word = await openWord(t, { respond(body, revision) {
        if (!body.objectEdit) return {};
        const rows = structuredClone(table.rows);
        rows[1].cells[0].paragraphs[0].runs = [run(body.objectEdit.text)];
        return { layout: { ...revision.layout, blocks: [{}, { table: { ...table, rows } }, {}] } };
    } });
    const { editor, byId } = word;
    for (const mode of ['suggesting', 'viewing']) {
        word.selectCell(1, 2);
        assert.equal(byId('word-table-layout').disabled, false);
        word.input('review-mode', mode, 'change');
        assert.equal(word.document.body.dataset.mode, mode);
        for (const id of ['word-table-layout', 'word-insert-table', 'word-insert-picture']) {
            assert.equal(byId(id).disabled, true, id);
        }
        assert.equal(editor.querySelector('[data-object-edit]'), null);
        assert.equal(editor.querySelector('[data-word-cell]'), null);
        word.input('review-mode', 'editing', 'change');
    }
    editor.querySelector('[data-table-paragraph="2"]').click();
    assert.equal(byId('object-title').textContent, 'Edit table text');
    word.input('object-text', 'Updated cell text');
    await word.submit();
    assert.deepEqual(word.requests, [{
        version: 'v1', token: 'token-1', objectEdit: { source: 1, tableParagraph: 2, text: 'Updated cell text' },
    }]);
    assert.equal(editor.querySelector('[data-table-paragraph="2"]').textContent, 'Updated cell text');
    word.click('word-table-layout');
    assert.equal(byId('object-title').textContent, 'Table layout');
    assert.equal(byId('word-table-context').textContent, 'Row 2, column 3');
});
