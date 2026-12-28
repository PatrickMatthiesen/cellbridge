import assert from 'node:assert/strict';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, assertSameNodes, closeAfterTest } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const { outputFiles: [script] } = await build({
    stdin: {
        contents: `
            export { pagePlugin, paragraphStyle, retainTableBreaks, setPageSize } from './word-layout.js';
            export { tableDOM } from './word-tables.js';
            export { DecorationSet, DOMSerializer, EditorState, EditorView, Plugin, Schema,
                history, undo, undoDepth } from './word-engine.js';
        `,
        resolveDir: fileURLToPath(assets),
    },
    bundle: true,
    format: 'iife',
    globalName: 'word',
    write: false,
});

function editorFixture(t, data, { wrapAt = Infinity, appendOrigin = false, ignoreMergedHeight = false } = {}) {
    const { window } = new JSDOM('<div id="paper"></div>', { runScripts: 'outside-only' });
    window.eval(script.text);
    const { document, word } = window;
    Object.defineProperty(document, 'fonts', { value: new window.EventTarget() });
    const queue = new Map();
    let nextFrame = 0;
    window.requestAnimationFrame = callback => {
        queue.set(++nextFrame, callback);
        return nextFrame;
    };
    window.cancelAnimationFrame = frame => queue.delete(frame);
    window.matchMedia = () => ({ matches: false });
    let notifyResize;
    window.ResizeObserver = class {
        constructor(callback) { notifyResize = callback; }
        observe() {}
        disconnect() {}
    };

    const measurements = [];
    let decorationBuilds = 0;
    const createDecorations = word.DecorationSet.create;
    word.DecorationSet.create = (...args) => {
        decorationBuilds++;
        return createDecorations(...args);
    };

    let lineHeight = 24;
    let width = 300;
    function cellHeight(cell) {
        return Array.from(cell.children).reduce((sum, child) => sum + height(child), 0);
    }
    function height(element) {
        if (element.matches('.word-page-gap, .word-table-gap, .word-repeated-header, .word-row-extension') &&
            paper.classList.contains('word-measuring')) return 0;
        if (element.classList.contains('word-page-gap')) return Math.max(parseFloat(element.style.height) || 0, 1);
        if (element.matches('.word-table-gap, .word-row-extension')) return parseFloat(element.style.height) || 0;
        if (element.tagName === 'TR') {
            const extension = !ignoreMergedHeight && !paper.classList.contains('word-measuring')
                ? parseFloat(element.style.getPropertyValue('--word-merged-row-height')) || 0 : 0;
            return Math.max(extension, ...Array.from(element.cells, cellHeight), 0);
        }
        if (element.classList.contains('word-table-wrap')) {
            return Array.from(element.firstElementChild.rows).reduce((sum, row) => sum + height(row), 0);
        }
        if (element.hasAttribute('data-marker')) return 0;
        const lines = element.textContent.split('\n').reduce((sum, line) =>
            sum + Math.max(1, Math.ceil(line.length / wrapAt)), 0);
        return lines * (parseFloat(element.style.lineHeight) || lineHeight);
    }
    function advance(element) {
        const measuring = paper.classList.contains('word-measuring');
        const gap = element.classList.contains('word-page-gap');
        if (gap && measuring) return 0;
        // Model evenly balanced text between full-width spanners.
        const columns = measuring || gap || element.matches('.word-table-wrap') ? 1 : page.columns ?? 1;
        return height(element) / columns + (parseFloat(element.style.marginBottom) || 0);
    }
    // Simulate block and table geometry with and without page furniture.
    window.HTMLElement.prototype.getBoundingClientRect = function () {
        const measuring = paper.classList.contains('word-measuring');
        measurements.push({ element: this, measuring });
        if (this.classList.contains('ProseMirror')) {
            const contentHeight = Array.from(this.children).reduce((sum, child) => sum + advance(child), 32);
            return new window.DOMRect(0, 0, width, Math.max(144, contentHeight));
        }
        if (this.tagName === 'TR') {
            const table = this.closest('table');
            let top = blockTop(table.parentElement);
            for (const row of table.rows) {
                if (row === this) return new window.DOMRect(0, top, width, height(row));
                top += height(row);
            }
        }
        if (this.matches('td, th')) {
            const row = this.parentElement;
            const rows = Array.from(row.parentElement.rows);
            const span = rows.slice(rows.indexOf(row), rows.indexOf(row) + this.rowSpan);
            return new window.DOMRect(0, row.getBoundingClientRect().top, width, span.reduce((sum, row) => sum + height(row), 0));
        }
        if (this.matches('p, h1, h2, h3, blockquote') && this.parentElement?.matches('td, th')) {
            const cell = this.parentElement;
            const rect = cell.getBoundingClientRect();
            const free = rect.height - cellHeight(cell);
            const alignment = cell.style.verticalAlign;
            let top = rect.top + (alignment === 'bottom' ? free : alignment === 'middle' ? free / 2 : 0);
            for (const paragraph of this.parentElement.children) {
                if (paragraph === this) break;
                top += height(paragraph);
            }
            if (!measuring) top += (parseFloat(this.style.getPropertyValue('--word-row-offset')) || 0) +
                (parseFloat(cell.style.getPropertyValue('--word-merged-cell-offset')) || 0);
            return new window.DOMRect(0, top, width, height(this));
        }
        if (!this.parentElement?.classList.contains('ProseMirror')) return new window.DOMRect();
        return new window.DOMRect(0, blockTop(this), width, height(this));
    };
    window.Range.prototype.getClientRects = function () {
        const element = this.startContainer.nodeType === window.Node.ELEMENT_NODE
            ? this.startContainer : this.startContainer.parentElement;
        const paragraph = element.closest('p, h1, h2, h3, blockquote');
        const prefix = document.createRange();
        prefix.selectNodeContents(paragraph);
        prefix.setEnd(this.startContainer, this.startOffset);
        const start = prefix.toString().length;
        const end = start + this.toString().length;
        const { top } = paragraph.getBoundingClientRect();
        const line = parseFloat(paragraph.style.lineHeight) || lineHeight;
        const rects = [];
        for (let index = Math.floor(start / wrapAt); index <= Math.floor((end - 1) / wrapAt); index++) {
            rects.push(new window.DOMRect(0, top + index * line + 2, width, line - 4));
        }
        return rects;
    };
    window.Range.prototype.getBoundingClientRect = function () { return this.getClientRects()[0]; };
    function blockTop(element) {
        let top = 16;
        for (const child of element.parentElement.children) {
            if (child === element) return top;
            top += advance(child);
        }
        throw new Error('Editor child missing');
    }

    const paper = document.querySelector('#paper');
    const schema = new word.Schema({
        nodes: {
            doc: { content: 'block+' },
            paragraph: {
                content: 'text*',
                group: 'block',
                attrs: { key: { default: null }, layout: { default: null }, tag: { default: 'p' } },
                toDOM: node => node.attrs.layout?.table ? [
                    'div', { class: 'word-table-wrap', contenteditable: 'false' }, word.tableDOM(node.attrs.layout.table, [], true),
                ] : [node.attrs.tag, {
                    'data-marker': node.attrs.layout?.pageBreak ? '' : null,
                    style: word.paragraphStyle(node.attrs.layout?.paragraph) || null,
                }, 0],
            },
            picture: {
                group: 'block', attrs: { key: {} },
                toDOM: () => ['div', { contenteditable: 'false' }, ['img']],
            },
            text: {},
        },
        marks: { origin: { toDOM: () => ['span', 0] } },
    });
    const blocks = data.map(([text, tag, layout], key) =>
        tag === 'picture' ? schema.nodes.picture.create({ key }) :
            schema.nodes.paragraph.create({ key, tag, layout }, text ? schema.text(text) : null));
    let page = { height: 108, footer: [{ text: 'Page \f of \v', align: 'right' }] };
    const plugins = [word.history(), word.pagePlugin(() => page)];
    if (appendOrigin) plugins.push(new word.Plugin({
        appendTransaction(transactions, _, state) {
            const first = state.doc.firstChild.firstChild;
            if (transactions.some(tr => tr.docChanged) && first && !first.marks.length) {
                return state.tr.addMark(1, 1 + first.nodeSize, schema.marks.origin.create());
            }
        },
    }));
    const view = new word.EditorView(paper, {
        state: word.EditorState.create({
            doc: schema.nodes.doc.create(null, blocks),
            plugins,
        }),
        attributes: { style: 'padding: 16px' },
    });
    closeAfterTest(t, window, undefined, view);
    function flush() {
        for (const [id, callback] of [...queue]) {
            queue.delete(id);
            callback();
        }
        assert.equal(queue.size, 0, 'Pagination must not queue another frame by itself');
    }
    function pages() {
        const result = [[]];
        for (const child of view.dom.children) {
            if (child.classList.contains('word-page-gap')) result.push([]);
            else if (!child.hasAttribute('data-marker')) result.at(-1).push(child.textContent);
        }
        return result;
    }
    return {
        paper, view, word, flush, pages, page,
        setPage(changes) {
            page = { ...page, ...changes };
            word.setPageSize(page);
            view.updateState(view.state);
        },
        resize(height) { lineHeight = height; notifyResize(); },
        resizeWidth(value) { width = value; notifyResize(); },
        notifyResize: () => notifyResize(),
        pendingFrames: () => queue.size,
        measurements,
        decorationBuilds: () => decorationBuilds,
        footers: () => [...paper.querySelectorAll('.word-footer')].map(footer => footer.textContent),
        frames: () => [...paper.querySelectorAll('.word-page-frame')],
    };
}

test('pagination keeps headings with the next block and honors both explicit break types', t => {
    const { flush, pages, footers, frames } = editorFixture(t, [
        ['A'], ['B'], ['C'], ['Heading', 'h1'], ['Subheading', 'h2'], ['Body'],
        ['Forced', 'p', { paragraph: { breakBefore: true } }],
        ['', 'p', { pageBreak: true }], ['After marker'],
    ]);
    flush();
    assert.deepEqual(pages(), [['A', 'B', 'C'], ['Heading', 'Subheading', 'Body'], ['Forced'], ['After marker']]);
    assert.deepEqual(footers(), ['Page 1 of 4', 'Page 2 of 4', 'Page 3 of 4', 'Page 4 of 4']);
    assert.deepEqual(frames().map(frame => frame.style.height), ['144px', '144px', '144px', '144px']);
});

test('columns balance between page gaps and preserve hard breaks, page fields and undo', t => {
    const first = [...'ABCDEFGH'];
    const { paper, view, word, flush, setPage, pages, frames, footers } = editorFixture(t, [
        ...first.map(text => [text]), ['Heading', 'h1'], ['Body'],
        ['Forced', 'p', { paragraph: { breakBefore: true } }],
        ['', 'p', { pageBreak: true }], ['After marker'],
    ]);
    const root = paper.ownerDocument.documentElement;
    setPage({ columns: 2 });
    flush();
    assert.equal(root.style.getPropertyValue('--page-column-gap'), '36pt');
    assert.deepEqual(pages(), [first, ['Heading', 'Body'], ['Forced'], ['After marker']]);
    assert.deepEqual(frames().map(frame => frame.style.top), ['0px', '164px', '328px', '492px']);
    assert.equal(paper.querySelector('.word-page-gap').style.height, '68px');
    assert.equal(footers().at(-1), 'Page 4 of 4');

    setPage({ columns: 3, columnGap: 0 });
    flush();
    assert.equal(root.style.getPropertyValue('--page-columns'), '3');
    assert.equal(root.style.getPropertyValue('--page-column-gap'), '0pt');
    assert.deepEqual(pages(), [[...first, 'Heading', 'Body'], ['Forced'], ['After marker']]);
    view.dispatch(view.state.tr.insertText('\n'.repeat(5), 2));
    flush();
    assert.equal(footers().at(-1), 'Page 4 of 4');
    assert.equal(word.undoDepth(view.state), 1);
    assert.ok(word.undo(view.state, view.dispatch));
    flush();
    assert.equal(footers().at(-1), 'Page 3 of 3');
    setPage({ columns: 1 });
    flush();
    assert.equal(root.style.getPropertyValue('--page-columns'), '');
    assert.equal(root.classList.contains('word-multicolumn'), false);
    assert.equal(footers().at(-1), 'Page 5 of 5');
    assert.equal(word.undoDepth(view.state), 0);
});

test('native keepNext joins body paragraphs and can override the heading default', t => {
    const { flush, pages } = editorFixture(t, [
        ['A'], ['B'], ['C'], ['Lead', 'p', { paragraph: { keepNext: true } }], ['Body'],
        ['D'], ['Heading', 'h1', { paragraph: { keepNext: false } }], ['Next'],
    ]);
    flush();
    assert.deepEqual(pages(), [['A', 'B', 'C'], ['Lead', 'Body', 'D', 'Heading'], ['Next']]);
});

test('First-page stories can be blank or distinct and retain live fields and tabs across repagination', t => {
    const { resize, flush, frames, footers, setPage } = editorFixture(t, [['A'], ['B'], ['C'], ['D'], ['E']]);
    setPage({ differentFirstPage: true, firstHeader: [], firstFooter: [],
        header: [{ text: 'Depot', align: 'left' }] });
    flush();
    assert.deepEqual(frames().map(frame => frame.querySelector('.word-header').textContent), ['', 'Depot']);
    assert.deepEqual(footers(), ['', 'Page 2 of 2']);
    setPage({ firstHeader: [{ text: 'Cover', align: 'center' }],
        firstFooter: [{ text: 'Project\tPage \f of \v', align: 'left' }] });
    flush();
    assert.equal(frames()[0].querySelector('.word-header').textContent, 'Cover');
    const parts = () => [...frames()[0].querySelectorAll('.word-footer .word-tabs span')].map(span => span.textContent);
    assert.deepEqual(parts(), ['Project', 'Page 1 of 2']);
    resize(48);
    flush();
    assert.deepEqual(parts(), ['Project', 'Page 1 of 3']);
    assert.equal(footers()[2], 'Page 3 of 3');
    setPage({ differentFirstPage: false });
    flush();
    assert.equal(footers()[0], 'Page 1 of 3');
    assert.equal(frames()[0].querySelector('.word-header').textContent, 'Depot');
});

test('an oversized block extends its page and resize can bring content back', t => {
    const fixture = editorFixture(t, [['Lead'], ['A\nB\nC\nD\nE\nF'], ['Tail']]);
    const { flush, pages, frames } = fixture;
    flush();
    assert.deepEqual(pages(), [['Lead'], ['A\nB\nC\nD\nE\nF'], ['Tail']]);
    assert.equal(frames()[1].style.height, '176px');
    fixture.resize(12);
    flush();
    assert.deepEqual(pages(), [['Lead', 'A\nB\nC\nD\nE\nF', 'Tail']]);
    assert.equal(frames()[0].style.height, '144px');
});

test('typing and undo repaginate without replacing unchanged blocks or adding undo steps', t => {
    const { view, word, flush, pages, footers, frames } = editorFixture(t, [['A'], ['B'], ['C'], ['D']]);
    flush();
    const [frame] = frames();
    const block = view.dom.firstElementChild;
    const end = view.state.doc.content.size - 1;
    view.dispatch(view.state.tr.insertText('\nE', end));
    flush();
    assert.deepEqual(pages(), [['A', 'B', 'C'], ['D\nE']]);
    assert.deepEqual(footers(), ['Page 1 of 2', 'Page 2 of 2']);
    assert.equal(word.undoDepth(view.state), 1);
    assert.ok(word.undo(view.state, view.dispatch));
    flush();
    assert.deepEqual(pages(), [['A', 'B', 'C', 'D']]);
    assert.deepEqual(footers(), ['Page 1 of 1']);
    assert.equal(word.undoDepth(view.state), 0);
    assertSameNode(frames()[0], frame);
    assertSameNode(view.dom.firstElementChild, block);
});

test('ordinary typing maps break and dot leader decorations and measures only the edited paragraph', t => {
    const fixture = editorFixture(t, [
        ['A'], ['B'], ['C'], ['D'], ['E\t', 'p', { paragraph: { dotLeader: 100 } }],
        ['F', 'p', { paragraph: { breakBefore: true } }],
    ], { appendOrigin: true });
    const { paper, view, flush, pages, measurements, decorationBuilds } = fixture;
    flush();
    const gaps = [...paper.querySelectorAll('.word-page-gap')];
    const leader = paper.querySelector('.word-dot-leader');
    const block = view.nodeDOM(0);
    const builds = decorationBuilds();
    measurements.length = 0;

    view.dispatch(view.state.tr.insertText('x', 2));
    view.dispatch(view.state.tr.insertText('y', 3));
    flush();

    assert.deepEqual(pages(), [['Axy', 'B', 'C', 'D'], ['E\t'], ['F']]);
    assert.equal(view.state.doc.firstChild.firstChild.marks[0].type.name, 'origin');
    assertSameNodes([...paper.querySelectorAll('.word-page-gap')], gaps);
    assertSameNode(paper.querySelector('.word-dot-leader'), leader);
    assert.equal(decorationBuilds(), builds);
    assertSameNodes(measurements.filter(({ element }) => element !== view.dom).map(({ element }) => element), [block]);
});

test('wraps reuse paragraph bounds, remap earlier typing and skip measuring unchanged page breaks', t => {
    const { view, flush, pages, measurements, notifyResize, pendingFrames, footers } = editorFixture(t, [
        ['A'], ['B'], ['C'], ['D'], ['E'], ['F'], ['G', 'p', { paragraph: { breakBefore: true } }], ['H'], ['I'],
    ]);
    flush();
    view.dispatch(view.state.tr.insertText('x', 2));
    flush();
    measurements.length = 0;
    view.dispatch(view.state.tr.insertText('\nZ', view.state.doc.content.size - 1));
    notifyResize();
    notifyResize();
    assert.equal(pendingFrames(), 1);
    assert.equal(measurements.length, 0, 'Pending edits absorb resize notifications without forcing layout');
    flush();
    assert.deepEqual(pages(), [['Ax', 'B', 'C', 'D'], ['E', 'F'], ['G', 'H', 'I\nZ']]);
    assertSameNodes(measurements.map(read => read.element), [view.dom, view.dom.lastElementChild, view.dom]);
    const end = view.state.doc.content.size - 1;
    for (const restore of [false, true]) {
        measurements.length = 0;
        view.dispatch(restore ? view.state.tr.insertText('\nZ', end - 2) : view.state.tr.delete(end - 2, end));
        flush();
        assertSameNodes(measurements.map(read => read.element), [view.dom, view.dom.lastElementChild, view.dom]);
    }

    measurements.length = 0;
    view.dispatch(view.state.tr.insertText('\nY', 3));
    flush();
    assert.deepEqual(pages(), [['Ax\nY', 'B', 'C'], ['D', 'E', 'F'], ['G', 'H', 'I\nZ']]);
    assert.deepEqual(footers(), ['Page 1 of 3', 'Page 2 of 3', 'Page 3 of 3']);
    assert.ok(measurements.every(read => !read.measuring), 'No need to hide gaps for a known height change');
    assert.deepEqual(measurements.filter(read => read.element.tagName === 'P').map(read => read.element.textContent),
        ['Ax\nY', 'D', 'G']);

    view.dispatch(view.state.tr.delete(3, 5));
    flush();
    assert.deepEqual(pages(), [['Ax', 'B', 'C', 'D'], ['E', 'F'], ['G', 'H', 'I\nZ']]);
});

test('a wrap reuses intact pictures and tables until the table needs a row break', t => {
    const table = { columns: [1000], rows: ['A', 'B'].map(text => ({
        cells: [{ paragraphs: [tableParagraph(text, 0)] }],
    })) };
    const { view, word, flush, measurements, paper, pages } = editorFixture(t, [
        ['Lead'], ['', 'picture'], ['', 'div', { table }], ['Tail'], ['More'],
    ]);
    flush();
    const rendered = paper.querySelector('.word-table');
    assert.deepEqual(pages(), [['Lead', '', 'AB'], ['Tail', 'More']]);
    measurements.length = 0;
    view.dispatch(view.state.tr.insertText('\nZ', view.state.doc.content.size - 1));
    flush();
    assert.deepEqual(pages(), [['Lead', '', 'AB'], ['Tail', 'More\nZ']]);
    assertSameNodes(measurements.map(read => read.element), [view.dom, view.dom.lastElementChild, view.dom]);

    measurements.length = 0;
    view.dispatch(view.state.tr.insertText('\nY', 5));
    flush();
    assert.ok(measurements.some(({ measuring, element }) => measuring && element.tagName === 'TR'));
    assert.equal(rendered.querySelector('.word-table-gap').nextSibling.textContent, 'B');
    assert.ok(word.undo(view.state, view.dispatch));
    flush();
    assertNoNode(rendered.querySelector('.word-table-gap'));
    assertSameNode(paper.querySelector('.word-table'), rendered);
    assert.deepEqual(pages(), [['Lead', '', 'AB'], ['Tail', 'More\nZ']]);
});

function layoutSnapshot({ paper, view, pages, frames }) {
    const furniture = [...view.dom.querySelectorAll('.word-page-gap, .word-table-gap, .word-repeated-header, .word-table-continuation')]
        .map(element => [element.className, element.style.cssText, element.nextElementSibling?.textContent]);
    const blocks = [];
    view.state.doc.forEach((node, pos) => {
        const { top, height } = view.nodeDOM(pos).getBoundingClientRect();
        blocks.push([node.attrs.key, top, height]);
    });
    return { furniture, blocks, pages: pages(), frames: frames().map(frame => frame.outerHTML), size: paper.style.cssText };
}

function assertFullLayout(fixture) {
    const incremental = layoutSnapshot(fixture);
    const window = fixture.paper.ownerDocument.defaultView;
    window.dispatchEvent(new window.Event('resize'));
    fixture.flush();
    assert.deepEqual(layoutSnapshot(fixture), incremental);
}

function tableBlock(label, count) {
    return ['', 'div', { table: { columns: [1000], rows: Array.from({ length: count }, (_, index) => ({
        header: index === 0, cells: [{ paragraphs: [tableParagraph(label + index, index)] }],
    })) } }];
}

test('wrapped edits reuse prefix and suffix bounds in a document with pictures and expanded tables', t => {
    const fixture = editorFixture(t, [
        ['Prefix'], tableBlock('First', 9), ['', 'picture'],
        ['Edit', 'p', { paragraph: { breakBefore: true } }], ['Keep'], ['Together'],
        ['Anchor', 'h1', { paragraph: { breakBefore: true } }], tableBlock('Second', 9),
        ['', 'picture'], ['Suffix'],
    ]);
    const { view, flush, measurements, paper, footers, word } = fixture;
    flush();
    const headers = [...paper.querySelectorAll('.word-repeated-header')];
    assert.ok(headers.length >= 2);
    const firstCount = footers().length;
    const edit = view.dom.querySelectorAll(':scope > p')[1];
    const pos = view.posAtDOM(edit, 0) + 1;
    measurements.length = 0;
    view.dispatch(view.state.tr.insertText('\nWrap\nWrap\nWrap', pos));
    flush();
    assertSameNodes(measurements.filter(read => read.measuring && read.element !== view.dom).map(read => read.element),
        [edit]);
    assertSameNodes([...paper.querySelectorAll('.word-repeated-header')], headers);
    assert.equal(footers().length, firstCount + 1);
    assertFullLayout(fixture);
    assert.ok(word.undo(view.state, view.dispatch));
    flush();
    assert.equal(footers().length, firstCount);
    assertFullLayout(fixture);
});

for (const columns of [2, 3]) test(`edits in ${columns} columns reuse natural bounds across spanners`, t => {
    const fixture = editorFixture(t, [
        ...[...'ABCDEFGH'].map(text => [text]), tableBlock('Row', 2), ['', 'picture'],
        ['Edit', 'p', { paragraph: { breakBefore: true } }], ...[...'IJKLMNOPQRST'].map(text => [text]),
        ['Anchor', 'h1', { paragraph: { breakBefore: true } }], ['', 'picture'], ['Suffix'],
    ]);
    const { view, flush, measurements, setPage, footers, word } = fixture;
    setPage({ columns, differentFirstPage: true, firstHeader: [{ text: 'Cover', align: 'left' }],
        firstFooter: [{ text: 'First \f of \v', align: 'left' }] });
    flush();
    const edit = [...view.dom.children].find(element => element.textContent === 'Edit');
    const pos = view.posAtDOM(edit, 0) + 1;
    const count = footers().length;
    measurements.length = 0;
    view.dispatch(view.state.tr.insertText('\nWrap'.repeat(12), pos));
    flush();
    assertSameNodes(measurements.filter(read => read.measuring && read.element !== view.dom).map(read => read.element),
        [edit]);
    assert.ok(footers().length > count);
    assert.equal(footers()[0], 'First 1 of ' + footers().length);
    assertFullLayout(fixture);
    assert.ok(word.undo(view.state, view.dispatch));
    flush();
    assert.equal(footers().length, count);
    assertFullLayout(fixture);

    // A concurrent metric change invalidates the translation even if the
    // ResizeObserver notification arrived while the edit was already queued.
    measurements.length = 0;
    view.dispatch(view.state.tr.insertText('x', pos));
    fixture.resize(26);
    flush();
    assert.ok(measurements.some(({ measuring, element }) => measuring && element === view.dom.firstElementChild));
    assert.ok(measurements.some(({ measuring, element }) => measuring && element === view.dom.lastElementChild));
    assertFullLayout(fixture);
});

test('font loads, zoom and width changes invalidate cached bounds even with an edit already queued', t => {
    const { view, flush, measurements, resizeWidth, pendingFrames } = editorFixture(t, [
        ['A'], ['B'], ['C'], ['D'], ['E'],
    ]);
    const doc = view.dom.ownerDocument;
    flush();
    for (const change of [
        () => doc.fonts.dispatchEvent(new doc.defaultView.Event('loadingdone')),
        () => resizeWidth(270),
        () => { view.dom.currentCSSZoom = 1.1; },
    ]) {
        measurements.length = 0;
        view.dispatch(view.state.tr.insertText('x', 2));
        change();
        assert.equal(pendingFrames(), 1);
        flush();
        assert.equal(measurements.filter(read => read.measuring && read.element.tagName === 'P').length, 5);
    }
});

test('a wrap concealed by minimum height, paragraph spacing, and toggling a dot leader trigger full measurement', t => {
    const fixture = editorFixture(t, [
        ['First'], ['Next'], ['Tab', 'p', { paragraph: { dotLeader: 100 } }],
    ], { wrapAt: 6 });
    const { paper, view, flush, measurements } = fixture;
    flush();
    function expectFullMeasurement(transaction) {
        measurements.length = 0;
        view.dispatch(transaction);
        flush();
        assert.ok(measurements.some(({ element }) => element.textContent === 'Next'), 'Must measure the next block');
    }

    const before = view.dom.getBoundingClientRect().height;
    expectFullMeasurement(view.state.tr.insertText('ing', 6));
    assert.equal(view.dom.getBoundingClientRect().height, before, 'Minimum editor height conceals the wrap');
    expectFullMeasurement(view.state.tr.setNodeMarkup(0, null, {
        ...view.state.doc.firstChild.attrs, layout: { paragraph: { exactLineHeight: 40 } },
    }));
    assert.equal(view.nodeDOM(0).style.lineHeight, '40pt');

    const end = view.state.doc.content.size - 1;
    expectFullMeasurement(view.state.tr.insertText('\t', end));
    assert.equal(paper.querySelector('.word-dot-leader').textContent, 'Tab\t');
    expectFullMeasurement(view.state.tr.delete(end, end + 1));
    assertNoNode(paper.querySelector('.word-dot-leader'));
});

test('gap resize feedback and chrome styles do not schedule layout, but width and zoom do', async t => {
    const fixture = editorFixture(t, [['A'], ['B'], ['C'], ['D'], ['E']]);
    const { paper, view, flush, measurements, pendingFrames, notifyResize, resizeWidth } = fixture;
    flush();
    assert.ok(paper.querySelector('.word-page-gap'));
    notifyResize();
    assert.equal(pendingFrames(), 0);

    const rootStyle = paper.ownerDocument.documentElement.style;
    rootStyle.setProperty('--chrome-height', '120px');
    await Promise.resolve();
    assert.equal(pendingFrames(), 0);

    function expectFullMeasurement() {
        assert.equal(pendingFrames(), 1);
        measurements.length = 0;
        flush();
        assert.ok(measurements.some(({ element }) => element === view.nodeDOM(0)));
        notifyResize();
        assert.equal(pendingFrames(), 0);
    }
    resizeWidth(280);
    expectFullMeasurement();

    rootStyle.setProperty('--zoom', '1.2');
    await Promise.resolve();
    expectFullMeasurement();
});

test('pagination defers composition edits and relayouts on composition end or content load', t => {
    const { paper, view, flush, pages, measurements } = editorFixture(t, [['A'], ['B'], ['C'], ['D']]);
    const { Event } = paper.ownerDocument.defaultView;
    flush();
    measurements.length = 0;
    view.input.composing = true;
    view.dispatch(view.state.tr.insertText('\nE', view.state.doc.content.size - 1));
    flush();
    assert.equal(measurements.length, 0);
    assert.deepEqual(pages(), [['A', 'B', 'C', 'D\nE']]);

    view.input.composing = false;
    view.dom.dispatchEvent(new Event('compositionend', { bubbles: true }));
    flush();
    assert.deepEqual(pages(), [['A', 'B', 'C'], ['D\nE']]);

    measurements.length = 0;
    view.nodeDOM(0).dispatchEvent(new Event('load'));
    flush();
    assert.ok(measurements.some(({ element }) => element.textContent === 'B'));
});

test('table breaks keep overlapping row spans together and repeat headers without edit or find targets', t => {
    const cell = (text, tableParagraph, rowSpan = 1) => ({
        rowSpan, paragraphs: [{ offset: 0, tableParagraph, runs: [{ text }], canEditText: true }],
    });
    const table = { columns: [1000, 1000], rows: [
        { header: true, cells: [cell('Repeat', 0), cell('Header', 1)] },
        { cells: [cell('A', 2)] },
        { cells: [cell('B', 3, 2)] },
        { cells: [cell('C', 4, 2)] },
        { cells: [cell('D', 5)] },
        { cells: [cell('E', 6)] },
        { cells: [cell('F', 7)] },
    ] };
    const { paper, view, word, flush, frames, resize, measurements, notifyResize, pendingFrames } = editorFixture(t, [
        ['Lead'], ['', 'div', { table }], ['Tail'],
    ]);
    flush();
    const rendered = paper.querySelector('.word-table');
    const originals = [...rendered.querySelectorAll('[data-object-edit]')];
    assert.equal(view.state.doc.childCount, 3);
    assert.equal(frames().length, 3);
    assert.deepEqual([...rendered.querySelectorAll('.word-table-gap')].map(gap => gap.nextSibling.nextSibling.textContent),
        ['B', 'E']);
    assert.equal(rendered.querySelectorAll('.word-repeated-header[inert][aria-hidden="true"]').length, 2);
    assert.equal(rendered.querySelectorAll('.word-repeated-header [data-object-edit], .word-repeated-header [tabindex]').length, 0);
    notifyResize();
    assert.equal(pendingFrames(), 0);

    const found = word.DOMSerializer.renderSpec(paper.ownerDocument, word.tableDOM(table, [
        { offset: 0, end: 6, className: 'find-match find-active' },
    ])).dom;
    word.retainTableBreaks(rendered, found);
    assertNoNode(found.querySelector('.word-repeated-header .find-active'));
    assert.deepEqual([...found.querySelectorAll('.word-table-gap')].map(gap => gap.style.height),
        [...rendered.querySelectorAll('.word-table-gap')].map(gap => gap.style.height));

    measurements.length = 0;
    resize(12);
    flush();
    const rowsMeasured = measurements.filter(({ element, measuring }) => measuring && element.tagName === 'TR')
        .map(({ element }) => element);
    assert.ok(rowsMeasured.includes(rendered.tHead.rows[0]));
    assert.equal(rowsMeasured.length, new Set(rowsMeasured).size);
    assert.equal(frames().length, 1);
    assert.equal(rendered.querySelectorAll('.word-table-gap, .word-repeated-header').length, 0);
    assertSameNodes([...rendered.querySelectorAll('[data-object-edit]')], originals);
    assert.equal(word.undoDepth(view.state), 0);
});

test('a header section taller than the page can break at its own row boundaries', t => {
    const table = { columns: [1000], rows: ['A', 'B', 'C', 'D', 'E'].map(text => ({
        header: true,
        cells: [{ paragraphs: [{ offset: 0, runs: [{ text }] }] }],
    })) };
    const { paper, flush, frames, resize } = editorFixture(t, [['', 'div', { table }]]);
    flush();
    assert.deepEqual(frames().map(frame => frame.style.height), ['144px', '144px']);
    assert.equal(paper.querySelector('.word-table-gap').nextSibling.textContent, 'E');
    assertNoNode(paper.querySelector('.word-repeated-header'));
    resize(12);
    flush();
    assert.equal(frames().length, 1);
    assertNoNode(paper.querySelector('.word-table-gap'));
});

const tableParagraph = (text, tableParagraph, options) => ({
    offset: 0, tableParagraph, runs: [{ text, bold: true }], canEditText: true, ...options,
});

test('switching columns clears and restores table splits without replacing the table', t => {
    const paragraphs = Array.from({ length: 6 }, (_, index) => tableParagraph('Row', index));
    const table = { columns: [1000], rows: [{ cells: [{ paragraphs }] }] };
    const { paper, flush, frames, setPage } = editorFixture(t, [['', 'div', { table }]]);
    flush();
    const row = paper.querySelector('.word-split-row');
    assert.ok(row);
    setPage({ columns: 2 });
    flush();
    assertNoNode(paper.querySelector('.word-split-row, .word-table-continuation, .word-row-extension'));
    assert.deepEqual(frames().map(frame => frame.style.height), ['176px']);
    setPage({ columns: 1 });
    flush();
    assertSameNode(paper.querySelector('.word-split-row'), row);
    assert.equal(frames().length, 2);
});

test('one tall row continues inside the original cells and repeats an inert header', t => {
    const table = { columns: [1000, 1000], rows: [
        { header: true, cells: [{ paragraphs: [tableParagraph('Header A', 0)] },
            { paragraphs: [tableParagraph('Header B', 1)] }] },
        { cells: [{ paragraphs: Array.from({ length: 10 }, (_, index) => tableParagraph('A' + index, index + 2)) },
            { paragraphs: [tableParagraph('B', 12)] }] },
    ] };
    const fixture = editorFixture(t, [['Lead'], ['', 'div', { table }], ['Tail']]);
    const { paper, flush, frames, resize, notifyResize, pendingFrames, view, word } = fixture;
    const original = [...paper.querySelectorAll('[data-object-edit]')];
    flush();
    assert.deepEqual(frames().map(frame => frame.style.height), ['144px', '144px', '144px', '144px']);
    const row = paper.querySelector('.word-split-row');
    assert.equal(row.cells[0].textContent, 'A0A1A2A3A4A5A6A7A8A9');
    assert.equal(row.cells[1].textContent, 'B');
    assert.equal(row.cells[0].querySelectorAll('p.word-shifted-text').length, 8);
    assertNoNode(row.cells[1].querySelector('.word-shifted-text'));
    assertSameNodes([...paper.querySelectorAll('[data-object-edit]')], original);
    assert.equal(paper.querySelectorAll('.word-table-continuation[inert][aria-hidden="true"]').length, 3);
    assert.equal(paper.querySelectorAll('.word-table-continuation table').length, 3);
    assert.equal(word.undoDepth(view.state), 0);
    notifyResize();
    assert.equal(pendingFrames(), 0);

    resize(8);
    flush();
    assert.equal(frames().length, 1);
    assertNoNode(paper.querySelector('.word-split-row, .word-shifted-text, .word-table-continuation, .word-row-extension'));
    assertSameNodes([...paper.querySelectorAll('[data-object-edit]')], original);
});

test('a wrap can replan a continuing row using cached bounds for the surrounding blocks', t => {
    const table = { columns: [1000], rows: [
        { header: true, cells: [{ paragraphs: [tableParagraph('Header', 0)] }] },
        { cells: [{ paragraphs: Array.from({ length: 10 }, (_, index) => tableParagraph('Line ' + index, index + 1)) }] },
    ] };
    const fixture = editorFixture(t, [
        ['Prefix'], ['Edit'], ['', 'div', { table }], ['', 'picture'], ['Anchor'],
    ]);
    const { view, flush, measurements, paper } = fixture;
    flush();
    const row = paper.querySelector('.word-split-row');
    const edit = view.dom.querySelectorAll(':scope > p')[1];
    const editedPos = view.posAtDOM(edit, 0) + 1;
    const top = paper.querySelector('.word-table-continuation').style.top;
    measurements.length = 0;
    view.dispatch(view.state.tr.insertText('\nWrap', editedPos));
    flush();
    const readBlocks = measurements.filter(({ measuring, element }) => measuring && element.parentElement === view.dom);
    assertSameNodes(readBlocks.map(read => read.element), [edit]);
    assertSameNode(paper.querySelector('.word-split-row'), row);
    assert.notEqual(paper.querySelector('.word-table-continuation').style.top, top);
    assertFullLayout(fixture);
});

test('splits a wrapped paragraph between lines and retains rich text, selection and find across a break', t => {
    const text = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz';
    const table = { columns: [1000], rows: [{ cells: [{
        paragraphs: [tableParagraph(text, 0, { lineTwips: 480 })],
    }] }] };
    const { paper, flush, frames, word } = editorFixture(t, [['', 'div', { table }]], { wrapAt: 4 });
    const doc = paper.ownerDocument;
    const paragraph = paper.querySelector('.word-table p');
    const original = paragraph.querySelector('strong').firstChild;
    const selection = doc.getSelection();
    selection.setBaseAndExtent(original, 22, original, 13);
    flush();
    assert.equal(selection.toString(), text.slice(13, 22));
    assert.ok(selection.anchorNode.compareDocumentPosition(selection.focusNode) &
        doc.defaultView.Node.DOCUMENT_POSITION_PRECEDING);
    assert.equal(frames().length, 4);
    assert.deepEqual([...paragraph.children].map(part => part.textContent.length), [16, 16, 16, 4]);
    assert.equal(paragraph.querySelectorAll('strong').length, 4);
    assert.equal(paragraph.textContent, text);
    assert.equal(paper.querySelectorAll('[data-object-edit]').length, 1);

    const next = doc.createElement('div');
    const found = word.DOMSerializer.renderSpec(doc, word.tableDOM(table, [
        { offset: 14, end: 22, className: 'find-match find-active' },
    ], true)).dom;
    next.append(found);
    word.retainTableBreaks(paper.querySelector('.word-table'), found);
    assert.deepEqual([...found.querySelectorAll('.find-active')].map(hit => hit.textContent),
        [text.slice(14, 16), text.slice(16, 22)]);
    assert.equal(found.textContent, text);
    assert.equal(next.querySelectorAll('.word-table-continuation').length, 3);
});

test('oversized cantSplit rows, vertical merges with long content and rows with pictures keep extended pages', t => {
    const paragraphs = Array.from({ length: 6 }, (_, index) => tableParagraph(String(index), index));
    const picture = { width: 10, height: 10, alt: 'Photo', dataUrl: 'data:image/png;base64,abc' };
    const tables = [
        { rows: [{ cantSplit: true, cells: [{ paragraphs }] }] },
        { rows: [{ cells: [{ rowSpan: 2, paragraphs }] }, { cells: [{ paragraphs: [tableParagraph('B', 6)] }] }] },
        { rows: [{ cells: [{ paragraphs: [{ ...paragraphs[0], picture }, ...paragraphs.slice(1)] }] }] },
    ].map(table => ['', 'div', { table: { columns: [1000], ...table } }]);
    const { paper, flush, frames } = editorFixture(t, tables);
    flush();
    assertNoNode(paper.querySelector('.word-table-continuation, .word-split-row'));
    assert.equal(frames().length, 3);
    assert.ok(frames().every(frame => parseFloat(frame.style.height) > 144));
});

test('an oversized merged group breaks between source rows and keeps text, selection and Find', t => {
    let offset = 0;
    function paragraph(text, index) {
        const result = tableParagraph(text, index, { offset });
        offset += text.length + 1;
        return result;
    }
    const table = { columns: [1000, 1000], rows: [
        { header: true, cells: [{ paragraphs: [paragraph('Header', 0)] }, { paragraphs: [paragraph('Second', 1)] }] },
        ...Array.from({ length: 10 }, (_, index) => ({ cells: [
            ...(index === 0 ? [{ rowSpan: 10, verticalAlign: 'middle', paragraphs: [paragraph('Merged', 2)] }] : []),
            { paragraphs: [paragraph('Row ' + index, index + 3)] },
        ] })),
    ] };
    const { paper, flush, frames, resize, word, view, notifyResize, pendingFrames } =
        editorFixture(t, [['Lead'], ['', 'div', { table }], ['Tail']]);
    const doc = paper.ownerDocument;
    const rendered = paper.querySelector('.word-table');
    const originals = [...rendered.querySelectorAll('[data-object-edit]')];
    const merged = rendered.querySelector('[rowspan]');
    const text = merged.querySelector('strong').firstChild;
    const selection = doc.getSelection();
    selection.setBaseAndExtent(text, 5, text, 1);
    flush();

    assert.deepEqual(frames().map(frame => frame.style.height), Array(5).fill('144px'));
    assert.equal(merged.rowSpan, 10);
    assert.equal(rendered.tBodies[0].rows.length, 10);
    assertSameNodes([...rendered.querySelectorAll('[data-object-edit]')], originals);
    assertSameNode(selection.anchorNode, text);
    assert.equal(selection.anchorOffset, 5);
    assert.equal(selection.toString(), 'erge');
    assert.equal(word.undoDepth(view.state), 0);
    const continuations = [...paper.querySelectorAll('.word-table-continuation[inert][aria-hidden="true"]')];
    assert.equal(continuations.length, 3);
    assert.ok(continuations.every(overlay =>
        overlay.textContent === 'HeaderSecond' && !overlay.querySelector('[data-object-edit]')));
    const bounds = originals.map(element => element.getBoundingClientRect());
    for (const overlay of continuations) {
        const top = parseFloat(overlay.style.top) + rendered.parentElement.getBoundingClientRect().top;
        const bottom = top + parseFloat(overlay.style.height) + parseFloat(overlay.firstElementChild.style.height);
        assert.ok(bounds.every(rect => rect.bottom <= top || rect.top >= bottom));
    }
    notifyResize();
    assert.equal(pendingFrames(), 0);

    const mergedOffset = table.rows[1].cells[0].paragraphs[0].offset;
    const found = word.DOMSerializer.renderSpec(doc, word.tableDOM(table, [
        { offset: 0, end: 6, className: 'find-match' },
        { offset: mergedOffset, end: mergedOffset + 6, className: 'find-match find-active' },
    ], true)).dom;
    const next = doc.createElement('div');
    next.append(found);
    word.retainTableBreaks(rendered, found);
    assert.equal(found.querySelector('[rowspan] .find-active').textContent, 'Merged');
    assert.equal(found.textContent, rendered.textContent);
    assert.equal(next.querySelectorAll('.word-table-continuation').length, 3);
    assertNoNode(next.querySelector('.word-table-continuation .find-match'));
    assert.equal(found.querySelector('[rowspan]').style.getPropertyValue('--word-merged-cell-offset'),
        merged.style.getPropertyValue('--word-merged-cell-offset'));

    resize(6);
    flush();
    assert.equal(frames().length, 1);
    assertNoNode(paper.querySelector('.word-merged-row, .word-table-continuation'));
    assertSameNodes([...rendered.querySelectorAll('[data-object-edit]')], originals);
    assertSameNode(selection.anchorNode, text);
});

test('a merged group stays together when its text crosses every usable cut', t => {
    const cell = text => ({ paragraphs: [tableParagraph(text, 0)] });
    const table = { columns: [1000, 1000], rows: [
        { cells: [{ rowSpan: 2, verticalAlign: 'middle', ...cell('Merged') },
            { paragraphs: Array.from({ length: 3 }, () => tableParagraph('First', 1)) }] },
        { cells: [{ paragraphs: Array.from({ length: 3 }, () => tableParagraph('Second', 2)) }] },
    ] };
    const { paper, flush, frames } = editorFixture(t, [['', 'div', { table }]]);
    flush();
    assert.equal(frames().length, 1);
    assert.equal(frames()[0].style.height, '176px');
    assertNoNode(paper.querySelector('.word-merged-row, .word-table-continuation'));
});

test('a merged group stays together if the browser cannot extend rows by the planned height', t => {
    const cell = text => ({ paragraphs: [tableParagraph(text, 0)] });
    const table = { columns: [1000, 1000], rows: Array.from({ length: 6 }, (_, index) => ({ cells: [
        ...(index === 0 ? [{ rowSpan: 6, ...cell('Merged') }] : []), cell('Row ' + index),
    ] })) };
    const { paper, flush, frames } = editorFixture(t, [['', 'div', { table }]], { ignoreMergedHeight: true });
    flush();
    assert.deepEqual(frames().map(frame => frame.style.height), ['176px']);
    assertNoNode(paper.querySelector('.word-merged-row, .word-table-continuation'));
    assert.equal(paper.querySelector('[rowspan]').rowSpan, 6);
});
