import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import {
    cell, sheet, view, conflict, openWorkbook, openWorkbookWithResponder, formulaCell, clipboardEvent,
} from './workbook-merge.fixture.mjs';

test('table inputs reject a formula draft and accept numbers and quoted clipboard text', async t => {
    const tableInputs = [{ startRow: 2, startColumn: 2, endRow: 3, endColumn: 2 }];
    const original = view(1, [sheet('Sheet1', [cell('B2', 'before')], { layout: { tableInputs } })]);
    const editor = await openWorkbook(t, original, original);
    editor.edit('B2', '=1+2');
    assert.match(editor.notice(), /B2: Enter a value/);
    assert.equal(editor.element('cell-B2').textContent, 'before');
    await editor.advance(200);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET']);

    const { KeyboardEvent } = editor.value.ownerDocument.defaultView;
    editor.value.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }));
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.status(), 'Saved');
    editor.edit('B2', '7');
    editor.select('B3');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', '"=1+2"']]));
    editor.edit('C2', '=1+2');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'B2', value: '7' },
        { sheet: 'Sheet1', address: 'B3', value: '=1+2' },
        { sheet: 'Sheet1', address: 'C2', value: '=1+2', formula: true },
    ]);
});

test('table formula preflight leaves both fill and internal paste batches untouched', async t => {
    const tableInputs = [{ startRow: 2, startColumn: 2, endRow: 3, endColumn: 2 }];
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'source'), { ...formulaCell('=A5'), address: 'B1' }, cell('A2', 'keep'), cell('B2', 'keep'),
    ], { layout: { tableInputs } })]);
    const editor = await openWorkbook(t, original);
    const assertUntouched = () => {
        assert.match(editor.notice(), /B2: Enter a value/);
        assert.equal(editor.element('cell-A2').textContent, 'keep');
        assert.equal(editor.element('cell-B2').textContent, 'keep');
        assert.equal(editor.element('undo').disabled, true);
        assert.equal(editor.status(), 'Saved');
    };

    editor.select('A1:B2');
    editor.element('fill-down').click();
    assertUntouched();

    editor.select('A1:B1');
    const grid = editor.element('grid');
    const copied = clipboardEvent(grid, 'copy');
    editor.select('A2');
    clipboardEvent(grid, 'paste', copied);
    assertUntouched();
    await editor.advance(200);
    assert.deepEqual(editor.methods(), ['GET']);
});

test('fill and history retain text and numbers with identical spelling after autosave reconciliation', async t => {
    const sources = [cell('A1', '12.0'), cell('B1', '1E5')];
    const peer = cell('C1', 'peer change');
    const numeric = (value) => cell('A2', value, { rawType: 'number' });
    const original = view(1, [sheet('Sheet1', [...sources, numeric('12.0')])]);
    const fresh = view(2, [sheet('Sheet1', [...sources, numeric('12.0'), peer])]);
    const filled = [cell('A2', '12.0'), cell('B2', '1E5')];
    const saved = view(3, [sheet('Sheet1', [...sources, ...filled, peer])]);
    const undone = view(4, [sheet('Sheet1', [...sources, numeric('12.0'), peer])]);
    const redone = view(5, [sheet('Sheet1', [...sources, ...filled, peer])]);
    const editor = await openWorkbook(t, original, conflict, fresh, saved, undone, redone);
    editor.select('A1:B2');
    editor.element('fill-down').click();
    await editor.advance(1500);
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    const textChanges = [
        { sheet: 'Sheet1', address: 'A2', value: '12.0', literalType: 'string' },
        { sheet: 'Sheet1', address: 'B2', value: '1E5', literalType: 'string' },
    ];
    assert.deepEqual(editor.requests[1].body.changes, textChanges);
    assert.deepEqual(editor.requests[3].body.changes, textChanges);

    editor.element('undo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[4].body.changes, [
        { sheet: 'Sheet1', address: 'A2', value: '12.0', literalType: 'number' },
        { sheet: 'Sheet1', address: 'B2', value: '' },
    ]);

    editor.element('redo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[5].body.changes, textChanges);
    assert.equal(editor.element('cell-C1').textContent, peer.value);
});

test('typing with and without a leading apostrophe switches the type of the same value', async t => {
    const initial = view(1, [sheet('Sheet1', [cell('A1', '12.0', { rawType: 'number' })])]);
    const saved = view(2, [sheet('Sheet1', [cell('A1', '12.0')])]);
    const number = view(3, [sheet('Sheet1', [cell('A1', '12', { rawType: 'number' })])]);
    const editor = await openWorkbook(t, initial, saved, number);
    editor.edit('A1', "'12.0");
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: '12.0', literalType: 'string' }]);

    editor.edit('A1', '12.0');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: '12.0' }]);
});

test('typed numeric text saves exact digits and leaves pasted and existing apostrophes literal', async t => {
    const longId = '1234567890123456789012345678901234567890';
    const original = view(1, [sheet('Sheet1', [cell('A1', "'00"), cell('A2', "'123")])]);
    const editor = await openWorkbook(t, original, original);
    const { value } = editor;
    const { InputEvent } = value.ownerDocument.defaultView;
    value.focus();
    value.blur();
    editor.select('A2');
    value.focus();
    value.blur();
    editor.edit('A1', "'0012");
    editor.edit('B1', "'0012");
    editor.edit('C1', "'" + longId);
    editor.edit('D1', "'123");
    editor.select('E1');
    value.focus();
    value.value = "'0012";
    value.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertFromPaste' }));
    value.blur();
    editor.select('F1');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', "'0012"]]));
    editor.edit('G1', '=1+2');

    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: "'0012" },
        { sheet: 'Sheet1', address: 'B1', value: '0012', literalType: 'string' },
        { sheet: 'Sheet1', address: 'C1', value: longId, literalType: 'string' },
        { sheet: 'Sheet1', address: 'D1', value: '123', literalType: 'string' },
        { sheet: 'Sheet1', address: 'E1', value: "'0012" },
        { sheet: 'Sheet1', address: 'F1', value: "'0012" },
        { sheet: 'Sheet1', address: 'G1', value: '=1+2', formula: true },
    ]);
});

test('workbook recovery identifies numeric text, numbers, empty text, and blank cells', async t => {
    const otherCells = [cell('B1', ''), cell('D1', 'ordinary text')];
    const initial = view(1, [sheet('Sheet1', [cell('A1', '123'), ...otherCells])]);
    const latest = view(2, [sheet('Sheet1', [cell('A1', '123', { rawType: 'number' }), ...otherCells])]);
    const editor = await openWorkbookWithResponder(t, initial, (_, index) => [conflict, latest][index - 1], {
        configureWindow(window) {
            window.HTMLDialogElement.prototype.showModal = function () { this.setAttribute('open', ''); };
        },
    });
    editor.select('A1:D1');
    editor.element('bold').click();
    editor.save();
    await setImmediate();

    const { ownerDocument } = editor.value;
    ownerDocument.querySelector('.editor-recovery-action button').click();
    const [local, comparison] = editor.element('editor-recovery').querySelectorAll('textarea');
    assert.match(local.value, /A1\nText: 123\nTo enter as text, type: '123\nFormat: bold/);
    assert.match(comparison.value, /A1\nNumber: 123\nFormat: regular weight/);
    assert.match(local.value, /B1\nEmpty text/);
    assert.match(local.value, /C1\nBlank cell/);
    assert.match(local.value, /D1\nValue: ordinary text\nFormat: bold/);
});

test('internal paste retains numeric text and external paste still reads plain values', async t => {
    const original = view(1, [sheet('Sheet1', [cell('A1', '1E5\n')])]);
    const editor = await openWorkbook(t, original, original);
    const grid = editor.element('grid');
    const copied = clipboardEvent(grid, 'copy');
    editor.select('A2');
    clipboardEvent(grid, 'paste', copied);
    editor.select('A3');
    clipboardEvent(grid, 'paste', new Map([['text/plain', copied.get('text/plain')]]));
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A2', value: '1E5\n', literalType: 'string' },
        { sheet: 'Sheet1', address: 'A3', value: '1E5\n' },
    ]);
});

test('internal paste preserves an exact number and trailing empty text, including Undo during save', async t => {
    const raw = '0.33333333333333331';
    const numeric = (address, value) => cell(address, value, { rawType: 'number' });
    const sources = [numeric('A1', raw), cell('A2', '')];
    const before = [...sources, numeric('A3', '0.3333333333333333')];
    const original = view(1, [sheet('Sheet1', before)]);
    const saved = view(2, [sheet('Sheet1', [...sources, numeric('A3', raw), cell('A4', '')])]);
    const undone = view(3, [sheet('Sheet1', before)]);
    const firstSave = Promise.withResolvers();
    const editor = await openWorkbook(t, original, () => firstSave.promise, undone);
    const grid = editor.element('grid');
    editor.select('A1:A2');
    const copied = clipboardEvent(grid, 'copy');
    assert.equal(copied.get('text/plain'), raw + '\r\n');
    editor.select('A3');
    clipboardEvent(grid, 'paste', copied);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A3', value: raw, literalType: 'number' },
        { sheet: 'Sheet1', address: 'A4', value: '', literalType: 'string' },
    ]);

    editor.element('undo').click();
    firstSave.resolve(Response.json(saved));
    await setImmediate();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [
        { sheet: 'Sheet1', address: 'A3', value: '0.3333333333333333', literalType: 'number' },
        { sheet: 'Sheet1', address: 'A4', value: '' },
    ]);
});

test('out-of-range stored numbers reject Delete and replacement but accept format-only edits', async t => {
    const number = cell('B1', '1E-309', { rawType: 'number' });
    const original = view(1, [sheet('Sheet1', [cell('A1', 'keep'), number])]);
    const editor = await openWorkbook(t, original, original);
    const grid = editor.element('grid');
    editor.select('A1:B1');
    editor.shortcut('Delete', {});
    assert.match(editor.notice(), /B1.*numeric limits/);
    assert.equal(editor.element('cell-A1').textContent, 'keep');
    editor.select('A1');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'changed\t2']]));
    assert.match(editor.notice(), /B1.*numeric limits/);
    assert.equal(editor.element('cell-A1').textContent, 'keep');
    editor.edit('B1', '2');
    assert.match(editor.notice(), /B1.*numeric limits/);
    editor.shortcut('Escape', {});
    assert.equal(editor.value.value, number.value);
    assert.equal(editor.element('undo').disabled, true);

    editor.element('bold').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'B1', value: '', format: { bold: true }, formatOnly: true },
    ]);
});

test('pasting into validated cells distinguishes empty text from blank and respects text-only lists', async t => {
    const source = sheet('Source', [cell('A1', ''), cell('A2', '12', { rawType: 'number' })]);
    const layout = { validations: [{
        ranges: [{ startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 }], choices: ['12'], allowBlank: true,
    }] };
    const target = sheet('Inputs', [cell('A1', '12')], { layout });
    const original = view(1, [source, target]);
    const cleared = view(2, [source, sheet('Inputs', [], { layout })]);
    const editor = await openWorkbook(t, original, cleared);
    const grid = editor.element('grid');
    for (const address of ['A1', 'A2']) {
        editor.switchSheet('Source');
        editor.select(address);
        const copied = clipboardEvent(grid, 'copy');
        editor.switchSheet('Inputs');
        clipboardEvent(grid, 'paste', copied);
        assert.match(editor.notice(), /A1: Choose a value from the list/);
        assert.equal(editor.value.value, '12');
    }

    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Inputs', address: 'A1', value: '' }]);
});

test('fill down and right shift qualified ranges and preserve anchors, names, strings and function tokens', async t => {
    const original = view(1, [sheet('Sheet1', [])]);
    const editor = await openWorkbook(t, original, original);
    const formula = `=SUM('A1 O''Brien'!B$3:$C4,A1!$D5:E$6,a1:B2)+COUNTIF(Table1[A1],"A1 ""quoted""")+Limit.A1+XFE1+LOG10 (1E3)+DATE(2026,1,1)`;
    editor.edit('B2', formula);
    editor.select('B2:B3');
    editor.element('fill-down').click();
    editor.select('B2:C2');
    editor.element('fill-right').click();
    editor.save();
    await setImmediate();
    const changes = editor.requests[1].body.changes;
    assert.deepEqual(changes, [
        { sheet: 'Sheet1', address: 'B2', value: formula, formula: true },
        { sheet: 'Sheet1', address: 'B3', formula: true,
            value: `=SUM('A1 O''Brien'!B$3:$C5,A1!$D6:E$6,a2:B3)+COUNTIF(Table1[A1],"A1 ""quoted""")+Limit.A1+XFE1+LOG10 (1E3)+DATE(2026,1,1)` },
        { sheet: 'Sheet1', address: 'C2', formula: true,
            value: `=SUM('A1 O''Brien'!C$3:$C4,A1!$D5:F$6,B1:C2)+COUNTIF(Table1[A1],"A1 ""quoted""")+Limit.A1+XFE1+LOG10 (1E3)+DATE(2026,1,1)` },
    ]);
});

test('fill down and right preserve table selectors in compound lookup and logical formulas', async t => {
    const original = view(1, [sheet('Sheet1', [])]);
    const editor = await openWorkbook(t, original, original);
    const selectors = `+SUM(Sales[#Headers],Sales[[#Totals],[Amount]],Sales[[Qty]:[Amount]],Sales[@Amount],` +
        `Sales[[#This Row],[Amount]],[@Amount],[[#This Row],[A1]],Sales[ [Sales Amount]:[Net Amount] ],` +
        `Sales[[#Headers], [#Data], [A1]],Sales[[#Totals],[#Data]],Sales['[A1'] '# '@ O''Brien])`;
    const formula = `=IF(AND(A1>0,NOT(B1=$C$3)),XLOOKUP(A1,Sales[[#Data], [A1]],Sales[[#All],[Amount]],"A1 ""quoted"""),` +
        `INDEX(Sales[Sales Amount],MATCH(B1,$D1:D$4,0)))` + selectors;
    editor.edit('B2', formula);
    editor.select('B2:B3');
    editor.element('fill-down').click();
    editor.select('B2:C2');
    editor.element('fill-right').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'B2', value: formula, formula: true },
        { sheet: 'Sheet1', address: 'B3', formula: true,
            value: `=IF(AND(A2>0,NOT(B2=$C$3)),XLOOKUP(A2,Sales[[#Data], [A1]],Sales[[#All],[Amount]],"A1 ""quoted"""),` +
                `INDEX(Sales[Sales Amount],MATCH(B2,$D2:D$4,0)))` + selectors },
        { sheet: 'Sheet1', address: 'C2', formula: true,
            value: `=IF(AND(B1>0,NOT(C1=$C$3)),XLOOKUP(B1,Sales[[#Data], [A1]],Sales[[#All],[Amount]],"A1 ""quoted"""),` +
                `INDEX(Sales[Sales Amount],MATCH(C1,$D1:E$4,0)))` + selectors },
    ]);
});

test('copy and paste between sheets adjust both axes and preserve literal text beside formulas', async t => {
    const formula = `=SUM('A1 O''Brien'!C3:$D$4,A1!D$3:$D4)+COUNTIF(Table1[A1],"A1")+Limit_A1`;
    const original = view(1, [
        sheet('Sheet1', [{ ...formulaCell(formula), address: 'B2' }, cell('C3', '=SUM(A1)')]),
        sheet('Sheet2', []),
    ]);
    const editor = await openWorkbook(t, original, original);
    const grid = editor.element('grid');
    editor.select('B2:C3');
    const copied = clipboardEvent(grid, 'copy');
    assert.equal(copied.get('text/plain'), `"${formula.replaceAll('"', '""')}"\t\r\n\t=SUM(A1)`);
    // Clipboards may normalize row separators on paste.
    copied.set('text/plain', copied.get('text/plain').replaceAll('\r\n', '\n'));
    editor.switchSheet('Sheet2');
    editor.select('A1');
    clipboardEvent(grid, 'paste', copied);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet2', address: 'A1', formula: true,
            value: `=SUM('A1 O''Brien'!B2:$D$4,A1!C$3:$D3)+COUNTIF(Table1[A1],"A1")+Limit_A1` },
        { sheet: 'Sheet2', address: 'B2', value: '=SUM(A1)' },
    ]);
});

test('internal paste preserves table selectors and prefixed XLOOKUP while shifting both axes', async t => {
    const formula = `=_xlfn.XLOOKUP(C3,Sales[[#data],[A1]],Sales[Net Amount],"Sales[[#Data],[A1]]")` +
        `+OR(D$4>0,$B3=Sales[@[Sales Amount]],[[#This Row],[A1]]>0)`;
    const original = view(1, [sheet('Sheet1', [{ ...formulaCell(formula), address: 'B2' }]), sheet('Sheet2', [])]);
    const editor = await openWorkbook(t, original, original);
    const grid = editor.element('grid');
    editor.select('B2');
    const copied = clipboardEvent(grid, 'copy');
    editor.switchSheet('Sheet2');
    editor.select('A1');
    clipboardEvent(grid, 'paste', copied);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet2', address: 'A1', formula: true,
            value: `=_xlfn.XLOOKUP(B2,Sales[[#data],[A1]],Sales[Net Amount],"Sales[[#Data],[A1]]")` +
                `+OR(C$4>0,$B2=Sales[@[Sales Amount]],[[#This Row],[A1]]>0)` },
    ]);
});

test('one out-of-bounds reference leaves the entire pasted range untouched', async t => {
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'original'), cell('B1', 'keep'), cell('B2', 'copied'),
        { ...formulaCell('=A1'), address: 'C2' },
    ])]);
    const editor = await openWorkbook(t, original);
    const grid = editor.element('grid');
    editor.select('B2:C2');
    const copied = clipboardEvent(grid, 'copy');
    editor.select('A1');
    clipboardEvent(grid, 'paste', copied);
    assert.match(editor.notice(), /Cannot paste a formula into B1/);
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'keep');
    assert.equal(editor.status(), 'Saved');
});

for (const [range, layout, destination] of [
    ['A1:A2', { rowHeights: { 3: 0 } }, 'A3'],
    ['A1:B1', { columnWidths: { 3: 0 } }, 'C1'],
    ['A1:C2', { columnWidths: { 2: 0 } }, 'B3'],
    ['A1:A2', { rowHeights: { 3: 0 }, merges: [{ startRow: 3, startColumn: 1, endRow: 4, endColumn: 1 }] }, 'A3'],
]) {
    const merged = layout.merges ? ' at a merge anchor' : '';
    test(`AutoSum rejects the whole operation when ${destination} is hidden${merged}`, async t => {
        const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [cell('A1', '1'), cell('A2', '2')], { layout })]));
        editor.select(range);
        editor.element('auto-sum').click();
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), ['GET']);
        assert.match(editor.notice(), new RegExp('AutoSum needs a visible destination.*' + destination));
        assert.equal(editor.element('address').value, range);
    });
}

test('pasting into a reverse range with a hidden origin leaves every cell intact after Delete and Save', async t => {
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'hidden'), cell('A2', 'keep A2'), cell('A3', 'keep A3'),
    ], { layout: { rowHeights: { 1: 0 } } })]);
    const editor = await openWorkbook(t, original, original);
    editor.select('A3:A1');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'pasted']]));
    const notice = editor.notice();
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET']);
    assert.match(notice, /Paste needs a visible destination range/);
    assert.equal(editor.element('cell-A2').textContent, 'keep A2');
    assert.equal(editor.element('cell-A3').textContent, 'keep A3');
});

for (const [rows, hiddenRow] of [['one\ntwo', 2], ['one\ntwo\nthree', 2]]) {
    test(`paste rejects a hidden row ${hiddenRow} in a ${rows.split('\n').length}-row paste`, async t => {
        const original = view(1, [sheet('Sheet1', [cell('A1', 'keep')], { layout: { rowHeights: { [hiddenRow]: 0 } } })]);
        const editor = await openWorkbook(t, original, original);
        clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', rows]]));
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), ['GET']);
        assert.match(editor.notice(), /Paste needs a visible destination range/);
        assert.equal(editor.element('cell-A1').textContent, 'keep');
    });
}

test('a successful paste selects only the pasted range for Delete and Save', async t => {
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'old A1'), cell('A2', 'old A2'), cell('A3', 'keep A3'),
    ])]);
    const saved = view(2, [sheet('Sheet1', [cell('A3', 'keep A3')])]);
    const editor = await openWorkbook(t, original, saved);
    editor.select('A3:A1');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ntwo']]));
    assert.equal(editor.element('address').value, 'A1:A2');
    assert.equal(editor.element('grid').getAttribute('aria-activedescendant'), 'cell-A1');
    assert.equal(editor.element('cell-A2').textContent, 'two');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '' },
        { sheet: 'Sheet1', address: 'A2', value: '' },
    ]);
});

test('paste skips a read-only merge inside the range and saves both editable cells', async t => {
    const merge = { startRow: 1, startColumn: 2, endRow: 1, endColumn: 3 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const label = cell('B1', 'merged label', { readOnly: true });
    const original = view(1, [sheet('Sheet1', [label], options)]);
    const saved = view(2, [sheet('Sheet1', [cell('A1', 'one'), label, cell('D1', 'four')], options)]);
    const editor = await openWorkbook(t, original, saved);
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ttwo\tthree\tfour']]));
    assert.equal(editor.notice(), 'Skipped 2 read-only cells.');
    assert.equal(editor.element('address').value, 'A1:D1');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: 'one' },
        { sheet: 'Sheet1', address: 'D1', value: 'four' },
    ]);
    assert.equal(editor.element('cell-B1').textContent, 'merged label');
    assert.equal(editor.element('cell-B1').getAttribute('aria-colspan'), '2');
});

test('paste keeps a covered endpoint in the name box and Delete stays within the paste', async t => {
    const merge = { startRow: 1, startColumn: 2, endRow: 1, endColumn: 3 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const label = cell('B1', 'merged label', { readOnly: true });
    const outside = cell('D1', 'keep D1');
    const original = view(1, [sheet('Sheet1', [cell('A1', 'old A1'), label, outside], options)]);
    const saved = view(2, [sheet('Sheet1', [label, outside], options)]);
    const editor = await openWorkbook(t, original, saved);
    const grid = editor.element('grid');
    editor.select('D1:A1');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one\ttwo\tthree']]));
    assert.equal(editor.element('address').value, 'A1:C1');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A1');
    assert.equal(editor.element('cell-A1').textContent, 'one');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: '' }]);
});

test('a reverse paste keeps Delete on the pasted row when the endpoint anchor is above it', async t => {
    const merge = { startRow: 1, startColumn: 3, endRow: 2, endColumn: 3 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const outside = [
        cell('A1', 'keep A1'), cell('B1', 'keep B1'),
        cell('C1', 'merged label', { readOnly: true }), cell('D2', 'keep D2'),
    ];
    const original = view(1, [sheet('Sheet1', [...outside, cell('A2', 'old A2'), cell('B2', 'old B2')], options)]);
    const pasted = view(2, [sheet('Sheet1', [...outside, cell('A2', 'one'), cell('B2', 'two')], options)]);
    const cleared = view(3, [sheet('Sheet1', outside, options)]);
    const editor = await openWorkbook(t, original, pasted, cleared);
    const grid = editor.element('grid');
    editor.select('D2:A2');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one\ttwo\tthree']]));
    assert.equal(editor.notice(), 'Skipped 1 read-only cell.');
    assert.equal(editor.element('address').value, 'A2:C2');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A2');
    assert.equal(editor.element('selection').style.height, editor.element('cell-A2').style.height);
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'false');
    assert.equal(editor.element('cell-D2').getAttribute('aria-selected'), 'false');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A2', value: 'one' },
        { sheet: 'Sheet1', address: 'B2', value: 'two' },
    ]);
    assert.equal(editor.element('address').value, 'A2:C2');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [
        { sheet: 'Sheet1', address: 'A2', value: '' },
        { sheet: 'Sheet1', address: 'B2', value: '' },
    ]);
    for (const { address, value } of outside)
        assert.equal(editor.element('cell-' + address).textContent, value);
    editor.shortcut('ArrowRight', { shiftKey: true });
    assert.equal(editor.element('address').value, 'A2:D2');
});

test('a two-row paste selects and clears the whole rectangle around a read-only vertical merge', async t => {
    const merge = { startRow: 1, startColumn: 3, endRow: 2, endColumn: 3 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const outside = [cell('C1', 'merged label', { readOnly: true }), cell('D2', 'keep D2'), cell('A3', 'keep A3')];
    const editable = ['A1', 'B1', 'A2', 'B2'];
    const original = view(1, [sheet('Sheet1', [...editable.map(address => cell(address, 'old ' + address)), ...outside], options)]);
    const cleared = view(2, [sheet('Sheet1', outside, options)]);
    const editor = await openWorkbook(t, original, cleared);
    const grid = editor.element('grid');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one\ttwo\tthree\nfour\tfive\tsix']]));
    assert.equal(editor.notice(), 'Skipped 2 read-only cells.');
    assert.equal(editor.element('address').value, 'A1:C2');
    const outline = editor.element('selection');
    assert.equal(outline.hidden, false);
    assert.equal(outline.style.width, 3 * parseFloat(editor.element('cell-A1').style.width) + 'px');
    assert.equal(outline.style.height, editor.element('cell-C1').style.height);
    for (const address of [...editable, 'C1'])
        assert.equal(editor.element('cell-' + address).getAttribute('aria-selected'), 'true');
    for (const address of ['D2', 'A3'])
        assert.equal(editor.element('cell-' + address).getAttribute('aria-selected'), 'false');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, editable.map(address => ({ sheet: 'Sheet1', address, value: '' })));
    assert.equal(editor.element('address').value, 'A1:C2');
    assert.equal(editor.element('cell-C1').textContent, 'merged label');
});

test('a one-row paste keeps the highlight within the row and skips protected destinations', async t => {
    const merge = { startRow: 1, startColumn: 3, endRow: 2, endColumn: 3 };
    const protectedCells = [cell('B1', 'protected', { readOnly: true }), cell('C1', 'merged label', { readOnly: true })];
    const outside = [cell('A2', 'keep A2'), cell('B2', 'keep B2')];
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const original = view(1, [sheet('Sheet1', [cell('A1', 'old A1'), ...protectedCells, ...outside], options)]);
    const cleared = view(2, [sheet('Sheet1', [...protectedCells, ...outside], options)]);
    const editor = await openWorkbook(t, original, cleared);
    editor.select('A1:C1');
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'true');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ttwo\tthree']]));
    assert.equal(editor.notice(), 'Skipped 2 read-only cells.');
    assert.equal(editor.element('address').value, 'A1:C1');
    assert.equal(editor.element('selection').style.height, editor.element('cell-A1').style.height);
    assert.equal(editor.element('cell-B1').getAttribute('aria-selected'), 'true');
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'false');
    assert.equal(editor.element('cell-A2').getAttribute('aria-selected'), 'false');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: '' }]);
    editor.select('C1');
    assert.equal(editor.element('selection').style.height, editor.element('cell-C1').style.height);
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'true');
});

test('a reverse paste skips a covered origin and keeps the pasted bounds through Save and Delete', async t => {
    const merge = { startRow: 1, startColumn: 1, endRow: 2, endColumn: 1 };
    const options = { readOnlyRanges: [merge], layout: { merges: [merge] } };
    const outside = [cell('A1', 'merged label', { readOnly: true }), cell('D2', 'keep D2'), cell('B3', 'keep B3')];
    const original = view(1, [sheet('Sheet1', [...outside, cell('B2', 'old B2'), cell('C2', 'old C2')], options)]);
    const pasted = view(2, [sheet('Sheet1', [...outside, cell('B2', 'two'), cell('C2', 'three')], options)]);
    const cleared = view(3, [sheet('Sheet1', outside, options)]);
    const editor = await openWorkbook(t, original, pasted, cleared);
    const grid = editor.element('grid');
    editor.select('D2:A3');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one\ttwo\tthree']]));
    assert.equal(editor.notice(), 'Skipped 1 read-only cell.');
    assert.equal(editor.element('address').value, 'A2:C2');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-B2');
    assert.equal(editor.element('selection').style.width, 3 * parseFloat(editor.element('cell-B2').style.width) + 'px');
    assert.equal(editor.element('selection').style.height, editor.element('cell-B2').style.height);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'B2', value: 'two' },
        { sheet: 'Sheet1', address: 'C2', value: 'three' },
    ]);
    assert.equal(editor.element('address').value, 'A2:C2');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-B2');
    for (const { address } of outside)
        assert.equal(editor.element('cell-' + address).getAttribute('aria-selected'), 'false');
    editor.shortcut('Delete', {});
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [
        { sheet: 'Sheet1', address: 'B2', value: '' },
        { sheet: 'Sheet1', address: 'C2', value: '' },
    ]);
    for (const { address, value } of outside)
        assert.equal(editor.element('cell-' + address).textContent, value);
    editor.shortcut('ArrowRight', {});
    assert.equal(editor.element('address').value, 'C2');
});

test('saving another edit after a covered paste keeps Delete off the editable merge anchor', async t => {
    const merge = { startRow: 1, startColumn: 1, endRow: 2, endColumn: 1 };
    const anchor = { ...merge, endRow: 1 };
    const input = { startRow: 1, startColumn: 5, endRow: 1, endColumn: 5 };
    const options = { readOnlyRanges: [{ ...merge, startRow: 2 }], layout: { merges: [merge],
        validations: [{ ranges: [anchor, input], minimum: 0, maximum: 9, allowBlank: true }] } };
    const unchanged = [cell('A1', '1'), cell('D2', 'keep D2'), cell('B3', 'keep B3')];
    const original = view(1, [sheet('Sheet1', [...unchanged, cell('E1', '2')], options)]);
    const saved = view(2, [sheet('Sheet1', [...unchanged, cell('E1', '3')], options)]);
    const editor = await openWorkbook(t, original, saved);
    const grid = editor.element('grid');
    editor.edit('E1', '3');
    editor.select('D2:A3');
    clipboardEvent(grid, 'paste', new Map([['text/plain', 'one']]));
    assert.equal(editor.notice(), 'Skipped 1 read-only cell.');
    assert.equal(editor.element('address').value, 'A2');
    assert.equal(grid.getAttribute('aria-activedescendant'), null);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'E1', value: '3' }]);
    const addressAfterSave = editor.element('address').value;
    editor.shortcut('Delete', {});
    assert.deepEqual(
        { addressAfterSave, anchorAfterDelete: editor.element('cell-A1').textContent },
        { addressAfterSave: 'A2', anchorAfterDelete: '1' },
    );
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST']);
    for (const { address, value } of unchanged)
        assert.equal(editor.element('cell-' + address).textContent, value);
});

test('a one-row paste selects an editable vertical merge that Delete clears', async t => {
    const merge = { startRow: 1, startColumn: 3, endRow: 2, endColumn: 3 };
    const options = { readOnlyRanges: [{ ...merge, startRow: 2 }], layout: { merges: [merge],
        validations: [{ ranges: [merge], minimum: 0, maximum: 9, allowBlank: true }] } };
    const outside = [cell('A2', 'keep A2'), cell('B2', 'keep B2')];
    const original = view(1, [sheet('Sheet1', [cell('A1', 'old A1'), cell('B1', 'old B1'), cell('C1', '1'), ...outside], options)]);
    const cleared = view(2, [sheet('Sheet1', outside, options)]);
    const editor = await openWorkbook(t, original, cleared);
    const anchor = () => editor.element('cell-C1');
    editor.select('A1:C1');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ttwo\t3']]));
    assert.equal(editor.element('address').value, 'A1:C1');
    assert.equal(editor.element('selection').style.height, editor.element('cell-A1').style.height);
    assert.equal(anchor().textContent, '3');
    assert.equal(anchor().classList.contains('selected'), true);
    assert.equal(anchor().getAttribute('aria-selected'), 'true');
    editor.shortcut('Delete', {});
    assert.equal(anchor().textContent, '');
    assert.equal(anchor().getAttribute('aria-selected'), 'true');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '' },
        { sheet: 'Sheet1', address: 'B1', value: '' },
        { sheet: 'Sheet1', address: 'C1', value: '' },
    ]);
    assert.equal(anchor().getAttribute('aria-selected'), 'true');
    for (const { address, value } of outside)
        assert.equal(editor.element('cell-' + address).textContent, value);
});

test('paste rejects a hidden column even when a read-only merge covers it', async t => {
    const merge = { startRow: 1, startColumn: 2, endRow: 1, endColumn: 3 };
    const original = view(1, [sheet('Sheet1', [cell('A1', 'keep A1'), cell('D1', 'keep D1')], {
        readOnlyRanges: [merge], layout: { merges: [merge], columnWidths: { 3: 0 } },
    })]);
    const editor = await openWorkbook(t, original);
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'one\ttwo\tthree\tfour']]));
    assert.match(editor.notice(), /Paste needs a visible destination range. Check C1/);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET']);
    assert.equal(editor.element('cell-A1').textContent, 'keep A1');
    assert.equal(editor.element('cell-D1').textContent, 'keep D1');
});

test('fill leaves the entire range untouched for unsupported syntax or an out-of-bounds reference', async t => {
    const invalid = [
        "=SUM('Unclosed!A1)",
        '=SUM(Sales[[#Unknown],[A1]])',
        '=SUM(Sales[[#Headers],[#Totals],[A1]])',
        '=SUM(Sales[[#Data],[#Data],[A1]])',
        '=SUM(Sales[[#Data],[A1])',
        "=SUM(Sales[A1'])",
        '=SUM(A1:B2!C3)',
        '=SUM(A:A)',
        '=A1 B2',
        '=R1C1+A1',
        '=SUM([Book.xlsx]Sheet1!A1)',
        "=SUM('[Book.xlsx]Sheet1'!A1)",
        '=SUM([Book.xlsx]Sales[Amount])',
        '=SUM([Book.xlsx]!Rate)',
        '=A1#',
        '=A10000',
    ];
    const boundarySource = 'A' + invalid.length;
    const boundaryTarget = 'A' + (invalid.length + 1);
    const original = view(1, [sheet('Sheet1', [
        formulaCell('=A3'), cell('A2', 'keep'),
        cell(boundarySource, 'source'), cell(boundaryTarget, 'original'),
        ...invalid.map((formula, index) => ({ ...formulaCell(formula), address: 'B' + (index + 1) })),
    ])]);
    const editor = await openWorkbook(t, original);
    for (let index = 0; index < invalid.length; index++) {
        const row = index + 1;
        editor.select(`A${row}:B${row + 1}`);
        editor.element('fill-down').click();
        assert.match(editor.notice(), new RegExp(`Cannot fill B${row + 1}\\.`), invalid[index]);
        assert.equal(editor.status(), 'Saved');
    }
    editor.select('A2');
    assert.equal(editor.element('cell-A2').textContent, 'keep');
    editor.select(boundaryTarget);
    assert.equal(editor.element('cell-' + boundaryTarget).textContent, 'original');
});
