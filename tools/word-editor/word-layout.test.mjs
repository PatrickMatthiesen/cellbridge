import assert from 'node:assert/strict';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { JSDOM } from 'jsdom';
import { assertNoNode, closeAfterTest } from './test-assets.mjs';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const { outputFiles: [script] } = await build({
    stdin: {
        contents: `
            export { pagePlugin } from './word-layout.js';
            export { EditorState, EditorView, Schema } from './word-engine.js';
        `,
        resolveDir: fileURLToPath(assets),
    },
    bundle: true, format: 'iife', globalName: 'word', write: false,
});

// Ten 20px lines fit on each page. The lead paragraph wraps every ten
// characters. Table paragraphs use the same geometry, including rich text.
function layout(t, texts) {
    const { window } = new JSDOM('<div id="paper"></div>', { runScripts: 'outside-only' });
    window.eval(script.text);
    const { document, word } = window;
    const paper = document.querySelector('#paper');
    let frame;
    window.requestAnimationFrame = callback => { frame = callback; return 1; };
    window.matchMedia = () => ({ matches: false });
    window.ResizeObserver = class { observe() {} disconnect() {} };
    const schema = new word.Schema({ nodes: {
        doc: { content: 'paragraph table' },
        paragraph: { content: 'text*', toDOM: () => ['p', 0] },
        table: {
            attrs: { layout: { default: { table: texts } } },
            toDOM: node => ['div', { class: 'word-table-wrap' }, ['table', { class: 'word-table' },
                ['tbody', ...node.attrs.layout.table.map(text => ['tr', ['td', ['p', { style: 'line-height:20px' },
                    ['strong', text.slice(0, 3)], text.slice(3) || ' ']]])]]],
        },
        text: {},
    } });
    const page = { height: 150 };
    const view = new word.EditorView(paper, { state: word.EditorState.create({
        doc: schema.node('doc', null, [
            schema.node('paragraph', null, schema.text('0123456789')), schema.node('table'),
        ]),
        plugins: [word.pagePlugin(() => page)],
    }) });
    closeAfterTest(t, window, undefined, view);
    const lead = view.dom.firstElementChild;
    const table = () => view.dom.lastElementChild.firstElementChild;
    const reads = [];
    let probes = 0;
    const height = p => 20 * Math.ceil(p.textContent.length / 10);
    const measuring = () => paper.classList.contains('word-measuring');
    function rowHeight(row) {
        if (row.matches('.word-table-gap')) return measuring() ? 0 : parseFloat(row.style.height) || 0;
        const extension = measuring() ? 0 : parseFloat(row.querySelector('.word-row-extension')?.style.height) || 0;
        return height(row.querySelector('p')) + extension;
    }
    function rowTop(row) {
        let top = height(lead);
        for (const previous of table().rows) {
            if (previous === row) break;
            top += rowHeight(previous);
        }
        return top;
    }
    function rect(y, height) {
        const zoom = view.dom.currentCSSZoom ?? 1;
        return new window.DOMRect(0, y * zoom, 200 * zoom, height * zoom);
    }
    window.HTMLElement.prototype.getBoundingClientRect = function () {
        reads.push({
            element: this, candidates: table().querySelectorAll('.word-split-row').length,
            positioned: [...paper.querySelectorAll('.word-table-continuation')].some(el => el.style.top),
        });
        if (this === view.dom) return rect(0, rowTop(null));
        if (this === lead) return rect(0, height(lead));
        if (this === table().parentElement || this === table()) return rect(height(lead), rowTop(null) - height(lead));
        const row = this.closest('tr');
        return rect(rowTop(row), rowHeight(row));
    };
    function lineRect(node, offset) {
        const p = node.parentElement.closest('p');
        const prefix = document.createRange();
        prefix.selectNodeContents(p);
        prefix.setEnd(node, offset);
        return rect(rowTop(p.closest('tr')) + 20 * Math.floor(prefix.toString().length / 10), 20);
    }
    window.Range.prototype.getBoundingClientRect = function () {
        probes++;
        return lineRect(this.startContainer, this.startOffset);
    };
    window.Range.prototype.getClientRects = function () {
        const first = lineRect(this.startContainer, this.startOffset);
        const last = lineRect(this.endContainer, this.endOffset - 1);
        return Array.from({ length: 1 + (last.top - first.top) / first.height }, (_, index) =>
            new window.DOMRect(0, first.top + index * first.height, first.width, first.height));
    };
    return {
        paper, view, table: table(), reads,
        flush() {
            reads.length = probes = 0;
            const callback = frame;
            frame = null;
            callback();
            assert.equal(frame, null);
            return probes;
        },
    };
}

test('wrapping above a table reuses its bounds and first measures rows when a page boundary crosses it', t => {
    const { view, table, reads, flush } = layout(t, Array(8).fill('cell'));
    flush();
    view.dispatch(view.state.tr.insertText('x', 11));
    flush();
    assert.ok(!reads.some(read => read.element === table.parentElement));
    assert.equal(reads.filter(read => read.element.tagName === 'TR').length, 0);
    assert.equal(table.rows.length, 8);

    view.dispatch(view.state.tr.insertText('0123456789', 12).setMeta('addToHistory', false));
    flush();
    assert.ok(!reads.some(read => read.element === table.parentElement));
    assert.ok(reads.some(read => read.element.tagName === 'TR'));
    assert.ok(table.rows[7].classList.contains('word-table-gap'));
    assert.equal(table.rows[7].style.height, '20px');
    view.dispatch(view.state.tr.delete(12, 22));
    flush();
    assertNoNode(table.querySelector('.word-table-gap'));
});

test('a replaced table with the same height uses its new row boundaries', t => {
    const { view, table, paper, flush } = layout(t, Array(10).fill('cell'));
    flush();
    assert.ok(table.rows[9].classList.contains('word-table-gap'));
    const replacement = [...Array(8).fill('cell'), 'a taller final row'];
    const pos = view.state.doc.firstChild.nodeSize;
    view.dispatch(view.state.tr.setNodeMarkup(pos, null, { layout: { table: replacement } })
        .setMeta('addToHistory', false));
    flush();
    const gap = paper.querySelector('.word-table-gap');
    assert.equal(gap.nextElementSibling.textContent, replacement.at(-1));
    assert.equal(gap.style.height, '40px');
});

test('wrapped rows search for text offsets only at page cuts and batch alignment and overlay writes', t => {
    const text = '0123456789'.repeat(32);
    const { view, table, paper, reads, flush } = layout(t, [text, text, text]);
    const probes = flush();
    const overlays = paper.querySelectorAll('.word-table-continuation');
    assert.equal(overlays.length, 9);
    assert.ok(probes > 0 && probes <= overlays.length * Math.ceil(Math.log2(text.length)), String(probes));
    const paragraphs = reads.filter(read => read.element.tagName === 'P' && table.contains(read.element));
    assert.deepEqual(paragraphs.map(read => read.candidates), [3, 3, 3]);
    assert.ok(!reads.some(read => read.element.tagName === 'TR' && read.positioned));
    const parts = () => [...table.querySelector('p').children].map(el => el.textContent.length);
    assert.deepEqual(parts(), [90, 100, 100, 30]);

    view.dom.currentCSSZoom = 1.5;
    view.dispatch(view.state.tr.insertText('x', 11));
    const nextProbes = flush();
    assert.ok(nextProbes > 0 && nextProbes <= 9 * Math.ceil(Math.log2(text.length)));
    assert.deepEqual(parts(), [80, 100, 100, 40]);
    assert.equal(table.querySelector('p').textContent, text);
    assert.equal(paper.querySelector('.word-table-continuation').style.top, '160px');
});
