import assert from 'node:assert/strict';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';
import { DOMSerializer } from 'prosemirror-model';
import { tableDOM } from '../../src/CellBridge.Editors.AspNetCore/Assets/word-tables.js';
import { assertNoNode, closeAfterTest } from './test-assets.mjs';

const paragraph = (offset, ...runs) => ({ offset, runs, style: 'normal', align: 'left' });
const cell = (...paragraphs) => ({ colSpan: 1, rowSpan: 1, paragraphs });

function render(t, table, matches) {
    const { window } = new JSDOM();
    closeAfterTest(t, window);
    return DOMSerializer.renderSpec(window.document, tableDOM(table, matches)).dom;
}

test('renders column widths, merged cells and rich paragraphs as an HTML table', t => {
    const p = paragraph(0, { text: 'Title', bold: true, italic: true, color: '#315b87' });
    p.align = 'center';
    p.layout = { after: 6, font: 'Calibri' };
    const merged = {
        ...cell(p, paragraph(6, { text: 'Line\nTwo' })),
        colSpan: 2, rowSpan: 2, width: { value: 3000, unit: 'twips' }, fill: '#ddeeff',
        verticalAlign: 'middle', padding: { left: 80, top: 0 },
        borders: { bottom: { style: 'double', points: 2, color: '#000000' } },
    };
    const table = render(t, {
        width: { value: 75, unit: 'percent' }, fixedLayout: true, columns: [2000, 1000, 800], align: 'center',
        rows: [{ header: true, cells: [merged, cell()] }, { cells: [cell(paragraph(16, { text: 'End' }))] }],
    });

    assert.equal(table.localName, 'table');
    assert.equal(table.style.width, '75%');
    assert.equal(table.style.tableLayout, 'fixed');
    assert.equal(table.querySelector('col').style.width, '100pt');
    const heading = table.rows[0].cells[0];
    assert.equal(heading.localName, 'th');
    assert.equal(heading.colSpan, 2);
    assert.equal(heading.rowSpan, 2);
    assert.equal(heading.style.backgroundColor, 'rgb(221, 238, 255)');
    assert.equal(heading.style.paddingLeft, '4pt');
    assert.equal(heading.style.paddingTop, '0pt');
    assert.equal(heading.style.verticalAlign, 'middle');
    assert.equal(heading.style.borderBottomStyle, 'double');
    assert.equal(heading.querySelector('p').style.textAlign, 'center');
    assert.equal(heading.querySelector('p').style.marginBottom, '6pt');
    assert.equal(heading.querySelector('em strong span').style.color, 'rgb(49, 91, 135)');
    assert.equal(heading.querySelectorAll('p')[1].textContent, 'Line\nTwo');
    assert.equal(table.rows[1].cells[0].localName, 'td');
    assertNoNode(table.tHead, 'A merged cell can span a header and a body row');
    assert.equal(table.tBodies[0].rows.length, 2);
});

test('puts leading header rows in a printable header section when their spans end there', t => {
    const table = render(t, {
        columns: [1000, 1000],
        rows: [
            { header: true, cells: [{ ...cell(), rowSpan: 2 }, cell()] },
            { header: true, cells: [cell()] },
            { cells: [cell(), cell()] },
            { header: true, cells: [cell(), cell()] },
        ],
    });

    assert.equal(table.tHead.rows.length, 2);
    assert.equal(table.tHead.rows[0].cells[0].rowSpan, 2);
    assert.equal(table.tBodies[0].rows.length, 2);
    assert.equal(table.tBodies[0].rows[1].cells[0].localName, 'th');
});

test('marks only rows with the projected cantSplit boolean', t => {
    const table = render(t, {
        columns: [1000],
        rows: [true, false, 'true', undefined].map(cantSplit => ({
            cantSplit, cells: [cell(paragraph(0, { text: 'Row' }))],
        })),
    });

    assert.deepEqual([...table.rows].map(row => row.hasAttribute('data-word-cant-split')),
        [true, false, false, false]);
});

test('maps search across UTF-16 runs and omitted table delimiters', t => {
    // The existing search projection is "A🐈B\tC\nD".
    const table = render(t, {
        columns: [1000, 1000],
        rows: [{ cells: [
            cell(paragraph(0, { text: 'A🐈', italic: true }, { text: 'B' })),
            cell(paragraph(5, { text: 'C' }), paragraph(7, { text: 'D' })),
        ] }],
    }, [
        { offset: 1, end: 6, className: 'find-match find-active' },
        { offset: 7, end: 8, className: 'find-match' },
    ]);

    assert.deepEqual([...table.querySelectorAll('.find-active')].map(hit => hit.textContent), ['🐈', 'B', 'C']);
    assert.equal(table.querySelector('em .find-active').textContent, '🐈');
    assert.equal(table.rows[0].cells[1].children[1].querySelector('.find-match').textContent, 'D');
    assert.equal(table.textContent, 'A🐈BCD');
});

test('renders nested tables in paragraph order with search offsets relative to the outer table', t => {
    const inner = text => ({ columns: [1000], rows: [{ cells: [cell(paragraph(text.offset, { text: text.value }))] }] });
    const table = render(t, {
        columns: [2000],
        rows: [{ cells: [{
            ...cell(paragraph(0, { text: 'Before' }), paragraph(17, { text: 'After' })),
            nestedTables: [
                { beforeParagraph: 1, table: inner({ offset: 7, value: 'Inner' }) },
                { beforeParagraph: 1, table: inner({ offset: 13, value: 'Two' }) },
            ],
        }] }],
    }, [{ offset: 9, end: 15, className: 'find-match' }, { offset: 17, end: 22, className: 'find-match' }]);

    const outer = table.rows[0].cells[0];
    assert.deepEqual([...outer.children].map(child => child.localName), ['p', 'table', 'table', 'p']);
    assert.deepEqual([...outer.querySelectorAll('.find-match')].map(hit => hit.textContent), ['ner', 'Tw', 'After']);
});

test('renders text literally and accepts only known CSS types', t => {
    const p = paragraph(0, { text: '<img src=x>', font: 'A"; position:fixed; color:red; "', size: '12; inset:0' });
    p.align = 'left; position:fixed';
    const table = render(t, {
        width: { value: '800; position:fixed', unit: 'twips' }, columns: ['100; color:red'], rows: [{ cells: [{
            ...cell(p), width: { value: 10, unit: 'pt; position:fixed' }, colSpan: '2 onclick=x',
            fill: 'blue; position:fixed', padding: { right: '0; position:fixed' },
            borders: { right: { style: 'solid; position:fixed', points: 2, color: '#000000' } },
        }] }],
    });

    assert.equal(table.textContent, '<img src=x>');
    assertNoNode(table.querySelector('img'));
    assert.equal(table.querySelector('td').getAttribute('style'), null);
    assert.equal(table.querySelector('td').getAttribute('colspan'), null);
    for (const element of [table, ...table.querySelectorAll('*')]) {
        assert.equal(element.style.position, '');
        assert.equal(element.style.color, '');
    }
});
