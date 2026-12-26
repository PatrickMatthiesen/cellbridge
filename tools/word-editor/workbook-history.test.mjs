import assert from 'node:assert/strict';
import { test } from 'node:test';
import { recordHistory, redo, undo } from '../../src/CellBridge.Editors.AspNetCore/Assets/workbook/state.js';

test('workbook history keeps the newest 200 whole actions and clears redo after a new edit', () => {
    const sheet = 'Sheet1';
    const cellAction = (address, value) => ({
        sheet, changes: [{ address, previous: { value: '' }, entry: { value } }],
    });
    const oldest = cellAction('A1', 'oldest');
    const structure = { sheet, command: { kind: 'insertRow', sheet, range: 'A1' }, restore: 'restore-proof' };
    const resize = { sheet, changes: [], resized: [{ axis: 'column', index: 1, previous: null, size: 20 }] };
    const edits = Array.from({ length: 197 }, (_, index) => cellAction('A2', String(index)));
    for (const action of [oldest, structure, resize, ...edits]) recordHistory(action);
    assert.equal(undo.length, 200);
    assert.equal(undo[0], oldest);

    const paste = { sheet, changes: [...cellAction('B1', 'first').changes, ...cellAction('B2', 'second').changes] };
    recordHistory(paste);
    assert.deepEqual(undo, [structure, resize, ...edits, paste]);
    assert.equal(undo[0], structure);
    assert.equal(undo.at(-1), paste);

    redo.push(undo.pop());
    const replacement = cellAction('B1', 'replacement');
    recordHistory(replacement);
    assert.deepEqual(undo, [structure, resize, ...edits, replacement]);
    assert.equal(redo.length, 0);
});
