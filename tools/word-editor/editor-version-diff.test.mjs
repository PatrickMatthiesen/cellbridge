import assert from 'node:assert/strict';
import { test } from 'node:test';
import { compareVersionModels, ComparisonLimitError } from '../../src/CellBridge.Editors.AspNetCore/Assets/editor-version-diff.js';

const word = (...paragraphs) => ({
    paragraphs: paragraphs.map(text => ({ runs: [{ text }] }))
});
const cell = (address, value, formula = null, rawType = 'number', resultType = null) =>
    ({ address, value, formula, rawType, resultType });
const sheet = (name, ...cells) => ({ name, cells });
const shape = (id, ...paragraphs) => ({ id, paragraphs: paragraphs.map(text => ({ text })) });
const slide = (slideId, ...shapes) => ({ slideId, shapes });
const deck = (...slides) => ({ deck: { slides } });

test('Word anchors insertions at matching paragraphs and ignores formatting-only run splits', () => {
    const before = word('Title', 'first', 'kept', 'last', 'tail');
    const after = word('Title', 'inserted', 'first', 'kept', 'updated', 'tail');
    after.paragraphs[0].runs = [{ text: 'Tit', bold: true }, { text: 'le' }];
    const { changes } = compareVersionModels('word', before, after);
    assert.deepEqual(changes, [
        { label: 'Paragraph 2', before: null, after: 'inserted', kind: 'Added' },
        { label: 'Paragraph 4 → 5', before: 'last', after: 'updated', kind: 'Changed' }
    ]);
    assert.deepEqual(compareVersionModels('word', word(''), word()).changes, [
        { label: 'Paragraph 1', before: '', after: null, kind: 'Removed' }
    ]);
});

test('Excel distinguishes formula, value and type changes and skips blank formatting records', () => {
    const before = { sheets: [
        sheet('Data', cell('A1', '1'), cell('B1', '2', '=A1+1', 'formula', 'number'),
            cell('C1', '1', null, 'text'), cell('D1', '5'), { ...cell('E1', '', null, 'blank'), repeat: 12 }),
        sheet('Former')
    ] };
    const after = { sheets: [
        sheet('Added'), sheet('Data', cell('A1', '2'), cell('B1', '2', '=A1', 'formula', 'number'),
            cell('C1', '1'), cell('F1', '0'))
    ] };
    const { changes } = compareVersionModels('workbook', before, after);
    assert.deepEqual(changes.map(({ label, kind }) => [label, kind]), [
        ['Data · A1', 'Changed'], ['Data · B1', 'Changed'], ['Data · C1', 'Changed'], ['Data · D1', 'Removed'],
        ['Data · F1', 'Added'], ['Sheet “Former”', 'Removed'], ['Sheet “Added”', 'Added']
    ]);
    assert.equal(changes[1].before.value, changes[1].after.value);
    assert.equal(changes[1].after.formula, '=A1');
    assert.equal(changes[2].before.type, 'text');
    assert.equal(changes[2].after.type, 'number');
});

test('Excel reports relative sheet moves and projected formula result changes', () => {
    const a = sheet('A', cell('A1', '1', '=B1', 'formula', 'number'));
    const b = sheet('B');
    const nextA = sheet('A', cell('A1', '2', '=B1', 'formula', 'number'));
    const { changes } = compareVersionModels('workbook', { sheets: [a, b] }, { sheets: [b, nextA] });
    assert.deepEqual(changes.map(({ label, kind }) => [label, kind]), [
        ['Sheet “A”', 'Moved'], ['A · A1', 'Changed'], ['Sheet “B”', 'Moved']
    ]);
});

test('PowerPoint uses slide IDs to distinguish additions, moves and edits', () => {
    const a = slide(256, shape(2, 'Title'), shape(3, 'First', 'Keep', 'Old'));
    const b = slide(257);
    const c = slide(258);
    const afterA = slide(256, shape(7, 'Callout'), shape(2, 'Title'), shape(3, 'First', 'Keep', 'New'));
    const inserted = slide(259, shape(12, 'New slide'));
    const { changes } = compareVersionModels('slides', deck(a, b, c), deck(b, inserted, afterA));
    assert.deepEqual(changes.map(({ label, kind }) => [label, kind]), [
        ['Slide 1 → 3', 'Moved'], ['Slide 1 → 3 · Shape 3 · Paragraph 3', 'Changed'],
        ['Slide 1 → 3 · Shape 1 · Paragraph 1', 'Added'], ['Slide 2 → 1', 'Moved'],
        ['Slide 3', 'Removed'], ['Slide 2', 'Added'], ['Slide 2 · Shape 1 · Paragraph 1', 'Added']
    ]);
});

test('PowerPoint includes projected table text and notes while ignoring shape geometry', () => {
    const tableShape = (text, x) => ({
        ...shape(5), x, table: { rows: [{ cells: [{ column: 1, text }] }] }
    });
    const before = { ...slide(256, tableShape('Budget', 12)), notes: { text: 'Old notes' } };
    const after = { ...slide(256, tableShape('Total', 100)), notes: { text: 'New notes' } };
    const { changes } = compareVersionModels('slides', deck(before), deck(after));
    assert.deepEqual(changes.map(({ label, before, after }) => [label, before, after]), [
        ['Slide 1 · Speaker notes', 'Old notes', 'New notes'],
        ['Slide 1 · Table 1, row 1, column 2', 'Budget', 'Total']
    ]);
});

test('comparison caps alignment work, retained rows and projected records', () => {
    const before = word(...Array.from({ length: 510 }, (_, i) => 'old ' + i));
    const after = word(...Array.from({ length: 510 }, (_, i) => 'new ' + i));
    const result = compareVersionModels('word', before, after);
    assert.equal(result.approximate, true);
    assert.equal(result.count, 510);
    assert.equal(result.changes.length, 200);
    const tooMany = Array(50_001).fill({ runs: [{ text: '' }] });
    assert.throws(() => compareVersionModels('word', { paragraphs: tooMany }, word()), ComparisonLimitError);
});
