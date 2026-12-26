import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { assertNoNode, assertSameNode, readAsset } from './test-assets.mjs';
import {
    id, cell, sheet, view, conflict, offline, unsupportedFill, base, fresh, saved, internalLink, openWorkbook,
    openWorkbookWithResponder, target, range, formulaCell, clipboardEvent,
} from './workbook-merge.fixture.mjs';

const numberText = [sheet('Sheet1', [cell('A1', '1')])];
for (const [reason, latest, initial = base] of [
    ['overlapping value', view(2, [sheet('Sheet1', [cell('A1', 'local')])])],
    ['overlapping formula', view(2, [sheet('Sheet1', [formulaCell('=2-1')])]),
        view(1, [sheet('Sheet1', [formulaCell('=1')])])],
    ['different raw type', view(2, [sheet('Sheet1', [cell('A1', '1', { rawType: 'number' })])]), view(1, numberText)],
    ['different target formatting', target({ format: { bold: true } })],
    ['different number format ID', target({ format: { numberFormat: 'date', numberFormatId: 15 } }),
        view(1, [sheet('Sheet1', [cell('A1', 'original', { format: { numberFormat: 'date', numberFormatId: 14 } })])])],
    ['different unsupported fill ID', target({ format: { ...unsupportedFill, fillId: 4 } }),
        view(1, [sheet('Sheet1', [cell('A1', 'original', { format: unsupportedFill })])])],
    ['different inherited formatting at a blank target',
        view(2, [sheet('Sheet1', [], { rowFormats: { 1: {} }, columnFormats: { 1: { numberFormat: 'percent' } } })]),
        view(1, [sheet('Sheet1', [], { columnFormats: { 1: { numberFormat: 'percent' } } })])],
    ['different target date system', view(2, [sheet('Sheet1', base.sheets[0].cells, { date1904: true })])],
    ['missing raw type', target({ rawType: undefined })],
    ['different scope', { ...fresh, mergeScope: 'replacement' }],
    ['missing fresh scope', { ...fresh, mergeScope: undefined }],
    ['no newer version', { ...fresh, version: base.version }],
    ['missing token', { ...fresh, csrfToken: '' }],
    ['read-only workbook', { ...fresh, canEdit: false }],
    ['read-only sheet', view(2, [sheet('Sheet1', base.sheets[0].cells, { readOnly: true })])],
    ['read-only cell', target({ readOnly: true })],
    ['read-only range at a blank target', view(2, [sheet('Sheet1', [], { readOnlyRanges: [range] })]), view(1, [sheet('Sheet1', [])])],
    ['table added at the edit target', view(2, [sheet('Sheet1', base.sheets[0].cells, { layout: { tableInputs: [range] } })])],
    ['renamed sheet', view(2, [sheet('Renamed', base.sheets[0].cells)])],
    ['reordered sheets', view(2, [sheet('Sheet2', []), ...base.sheets]), view(1, [...base.sheets, sheet('Sheet2', [])])],
    ['duplicate address', view(2, [sheet('Sheet1', [cell('A1', 'peer'), cell('A1', 'original')])])],
    ['unusable fresh view', view(2, [sheet('Sheet1', [], { readOnlyRanges: null })])],
    ['failed reread', offline],
]) {
    test('recovery stops on ' + reason, async t => {
        const editor = await openWorkbook(t, initial, conflict, latest);
        editor.edit('A1', 'local');
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
        assert.equal(editor.status(), 'Reload required');
        assert.equal(editor.value.value, 'local');
        assert.match(editor.notice(), /Copy your changes before reloading/);
        editor.autoSave();
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    });
}

test('the fill palette shows the last chosen color across selections and No fill is one undo step', async t => {
    const formatted = (version, fill) => view(version, [sheet('Sheet1', [
        cell('A1', 'Keep', { format: { bold: true, fill } }), cell('B1', 'Normal'),
    ])]);
    const editor = await openWorkbook(t, formatted(1, '#FFFFFF'), formatted(2, 'none'));
    const field = editor.element('fill-color');
    const document = field.ownerDocument;
    field.getClientRects = () => [field.getBoundingClientRect()];
    document.defaultView.eval(await readAsset('editor-colors.js'));
    const open = () => {
        field.click();
        return editor.element('editor-color-palette');
    };
    const checked = '[aria-pressed="true"]';
    const wrapper = editor.element('fill-color-tool');
    assert.equal(wrapper.style.getPropertyValue('--swatch'), '#FFFF00');
    assert.equal(open().querySelector(checked).dataset.color, '#ffff00');
    editor.element('editor-color-palette').querySelector('[data-color="#ffffff"]').click();
    assert.equal(wrapper.style.getPropertyValue('--swatch'), '#FFFFFF');
    editor.select('A1:B1');
    const mixed = open();
    assert.equal(mixed.querySelector(checked).dataset.color, '#ffffff');
    assert.equal(mixed.querySelector('input').value, '#FFFFFF');
    mixed.querySelector('.editor-color-reset').click();
    assertNoNode(editor.element('editor-color-palette'));
    assertSameNode(document.activeElement, editor.element('grid'));
    assert.equal(editor.element('cell-A1').style.fontWeight, 'bold');
    assert.equal(editor.element('fill-color-tool').dataset.state, 'none');
    assert.equal(editor.element('no-fill').disabled, true);
    const palette = open();
    const none = palette.querySelector('.editor-color-reset');
    assert.equal(none.textContent, 'No fill');
    assert.equal(none.getAttribute('aria-disabled'), 'true');
    assert.equal(none.getAttribute('aria-pressed'), 'false');
    assertSameNode(document.activeElement, palette.querySelector(checked));
    assert.equal(document.activeElement.dataset.color, '#ffffff');
    none.click();
    editor.element('undo').click();
    assert.equal(editor.element('cell-A1').style.getPropertyValue('--cell-fill'), '#FFFFFF');
    assert.equal(editor.element('fill-color-tool').dataset.state, 'mixed');
    editor.element('redo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true, format: { fill: 'none' } },
    ]);
    editor.select('B1');
    editor.element('apply-fill-color').click();
    assert.equal(editor.element('cell-B1').style.getPropertyValue('--cell-fill'), '#FFFFFF');
});

test('range formatting shows mixed state, undoes as a range and sends sparse format-only patches', async t => {
    const formula = cell('A1', '0', {
        rawType: 'formula', formula: '=0', calculated: true, resultType: 'number',
        format: { bold: true, color: '#AA0000', fill: '#FFEEAA', numberFormat: 'percent' },
    });
    const literal = cell('B1', '00100', { format: null });
    const initial = view(1, [sheet('Sheet1', [formula, literal])]);
    const formatted = view(2, [sheet('Sheet1', [
        { ...formula, format: { bold: true, italic: true, color: '#336699', numberFormat: 'percent' } },
        { ...literal, format: { bold: true, italic: true, color: '#336699' } },
    ])]);
    const editor = await openWorkbook(t, initial, formatted);
    const pressed = id => editor.element(id).getAttribute('aria-pressed');
    editor.select('A1:B1');
    assert.equal(pressed('bold'), 'mixed');
    assert.equal(pressed('italic'), 'false');
    assert.equal(pressed('no-fill'), null);
    assert.equal(editor.element('no-fill').disabled, false);
    assert.equal(editor.element('font-color-tool').dataset.state, 'mixed');
    assert.equal(editor.element('fill-color-tool').dataset.state, 'mixed');
    assert.equal(editor.element('number-format').value, 'mixed');
    assert.equal(editor.element('cell-A1').textContent, '0.00%');
    assert.equal(editor.value.value, '=0');

    assert.equal(editor.shortcut('b'), true);
    assert.equal(pressed('bold'), 'true');
    assert.equal(editor.element('cell-B1').style.fontWeight, 'bold');
    editor.element('undo').click();
    assert.equal(pressed('bold'), 'mixed');
    assert.equal(editor.element('cell-B1').style.fontWeight, '');
    editor.element('redo').click();
    assert.equal(pressed('bold'), 'true');

    assert.equal(editor.shortcut('i', { metaKey: true }), true);
    editor.choose('font-color', '#336699');
    editor.choose('fill-color', '#FA789B');
    assert.equal(editor.element('cell-A1').style.getPropertyValue('--cell-fill'), '#FA789B');
    assert.equal(editor.element('fill-color-tool').style.getPropertyValue('--swatch'), '#FA789B');
    editor.element('no-fill').click();
    assert.equal(pressed('no-fill'), null);
    assert.equal(editor.element('no-fill').disabled, true);
    assert.equal(editor.element('cell-A1').classList.contains('has-fill'), false);
    editor.element('undo').click();
    assert.equal(editor.element('cell-B1').style.getPropertyValue('--cell-fill'), '#FA789B');
    editor.element('redo').click();

    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'B1', value: '', formatOnly: true, format: { bold: true, italic: true, color: '#336699' } },
        { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true, format: { italic: true, color: '#336699', fill: 'none' } },
    ]);
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.value.value, '=0');
    assert.equal(editor.element('cell-A1').textContent, '0.00%');
    assert.equal(editor.element('cell-B1').textContent, '00100');
    assert.equal(editor.element('cell-B1').style.fontStyle, 'italic');
});

test('the grid formats numeric cells and dates while the formula bar shows raw values', async t => {
    const cells = [
        ['A1', '0', 'number', '0.00'],
        ['A2', '-0.125', 'percent', '-12.50%'],
        ['A3', '-1234.5', 'currency', '-$1,234.50'],
        ['A4', '0', 'date', '1899-12-31'],
        ['A5', '59.75', 'date', '1900-02-28'],
        ['A6', '60', 'date', '1900-02-29'],
        ['A7', '61', 'date', '1900-03-01'],
        ['A8', '-1', 'date', '-1'],
        ['A9', '45292', 'custom', '45292'],
        ['B1', '42', 'number', '42', 'string'],
        ['B2', '2026-03-01T10:00:00Z', 'date', '2026-03-01', 'date'],
        ['B3', '', 'currency', '', 'blank'],
    ];
    const initial = view(1, [
        sheet('Sheet1', cells.map(([address, raw, numberFormat, , rawType = 'number']) =>
            cell(address, raw, { rawType, format: { numberFormat } }))),
        sheet('1904', [
            cell('A1', '0', { rawType: 'number', format: { numberFormat: 'date' } }),
            cell('A2', '60', { rawType: 'number', format: { numberFormat: 'date' } }),
        ], { date1904: true }),
    ]);
    const editor = await openWorkbook(t, initial);
    for (const [address, raw, , formatted] of cells) {
        editor.select(address);
        assert.equal(editor.element('cell-' + address).textContent, formatted, address);
        assert.equal(editor.value.value, raw, address);
    }

    editor.select('A9');
    assert.equal(editor.element('number-format').value, 'custom');
    assert.equal(editor.element('number-format').disabled, true);
    assert.match(editor.element('number-format').title, /Use Excel/);
    editor.select('A8:A9');
    assert.equal(editor.element('number-format').value, 'mixed');
    assert.equal(editor.element('number-format').disabled, true);
    assert.equal(editor.element('bold').disabled, false);
    editor.switchSheet('1904');
    assert.equal(editor.element('cell-A1').textContent, '1904-01-01');
    assert.equal(editor.element('cell-A2').textContent, '1904-03-01');
    assert.equal(editor.value.value, '0');
});

function gridTextMeasurement(window) {
    window.CanvasRenderingContext2D = class {};
    window.HTMLCanvasElement.prototype.getContext = () => ({
        measureText: text => ({ width: text.length * 7 }),
    });
}

test('AutoFit measures a draft in a previously empty cell without committing it', async t => {
    const editor = await openWorkbookWithResponder(t, view(1, [sheet('Sheet1', [])]), undefined,
        { configureWindow: gridTextMeasurement });
    const draft = 'A longer label than the column';
    editor.edit('B2', draft, { draft: true });
    const { value, element } = editor;
    value.setSelectionRange(2, 8);
    const grid = element('grid');
    const divider = grid.querySelector('.axis-divider[data-axis="column"][data-index="1"]');
    divider.dispatchEvent(new grid.ownerDocument.defaultView.MouseEvent('dblclick', { bubbles: true }));
    assert.ok(parseFloat(element('cell-B2').style.width) >= draft.length * 7);
    assert.equal(value.value, draft);
    assertSameNode(grid.ownerDocument.activeElement, value);
    assert.deepEqual([value.selectionStart, value.selectionEnd], [2, 8]);
    await editor.advance(2000);
    assert.deepEqual(editor.methods(), ['GET']);
});

test('General numbers fit the grid while edits, clipboard and saves keep the raw values', async t => {
    const raw = '0.33333333333333331';
    const numeric = (address, value, options) => cell(address, value, { rawType: 'number', ...options });
    const layout = { columnWidths: { 1: 5, 2: 8, 3: 12, 4: 2 },
        appearances: { 1: { numberCode: '0.0%' } } };
    const cells = [
        numeric('A1', '38.0'), numeric('A2', '0.0'), numeric('B1', raw),
        numeric('B2', '123456789'), numeric('B3', '-0.00000012'),
        numeric('C1', '0.125', { format: { numberFormat: 'custom' }, appearanceId: 1 }),
        numeric('D1', '-0.125', { format: { numberFormat: 'percent' } }),
        numeric('C2', '0.30000000000000004'), cell('C3', '038.0'),
    ];
    const initial = view(1, [sheet('Sheet1', cells, { layout })]);
    const saved = view(2, [sheet('Sheet1', cells.map(record => record.address === 'B1'
        ? numeric('B1', '0.123456789123456') : record), { layout })]);
    const restored = view(3, initial.sheets);
    const editor = await openWorkbookWithResponder(t, initial, (_, index) => index === 1 ? saved : restored,
        { configureWindow: gridTextMeasurement });
    const at = address => editor.element('cell-' + address);
    for (const [address, expected] of [
        ['A1', '38'], ['A2', '0'], ['B1', '0.33333'], ['B2', '1.23E+8'], ['B3', '-1.2E-7'],
        ['C1', '12.5%'], ['D1', '#'], ['C2', '0.3'], ['C3', '038.0'],
    ]) assert.equal(at(address).textContent, expected, address);
    assert.equal(at('B1').title, '0.333333333333333');
    assert.equal(at('B1').getAttribute('aria-label'), at('B1').title);
    assert.equal(at('D1').title, '-12.50%');

    editor.select('B1');
    assert.equal(editor.value.value, raw);
    assert.equal(clipboardEvent(editor.element('grid'), 'copy').get('text/plain'), raw);
    editor.shortcut('F2', {});
    const input = editor.element('cell-editor');
    assert.equal(input.value, raw);
    input.dispatchEvent(new input.ownerDocument.defaultView.KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    editor.edit('B1', '0.123456789123456');
    assert.equal(at('B1').textContent, '0.12346');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'B1', value: '0.123456789123456' }]);
    editor.element('undo').click();
    assert.equal(editor.value.value, raw);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [{ sheet: 'Sheet1', address: 'B1', value: raw, literalType: 'number' }]);
});

test('text extends over empty cells without crossing blocked cells or painting over borders', async t => {
    const label = 'A wide worksheet label that needs adjacent cells';
    const cells = Array.from({ length: 10 }, (_, row) => cell((row === 7 ? 'D' : 'A') + (row + 1), label,
        row === 1 ? { appearanceId: 1 } : row === 8 ? { appearanceId: 3 } : {}));
    const border = '1px solid #000000';
    cells.push(cell('D1', 'Occupied'), cell('B2', '', { rawType: 'blank', appearanceId: 1 }),
        cell('D2', '', { rawType: 'blank', appearanceId: 4 }),
        cell('B3', '', { rawType: 'blank', appearanceId: 2 }),
        cell('B4', '', { rawType: 'blank', format: { fill: '#FFFF00' } }),
        cell('B5', '', { formula: '=NOCACHE()', rawType: 'formula' }),
        cell('B6', '', { rawType: 'formula', calculated: true, resultType: 'text' }));
    const layout = {
        defaultColumnWidth: 9, columnWidths: { 5: 0 },
        appearances: { 1: { bottom: border }, 2: { left: border }, 3: { horizontal: 'center' }, 4: { top: border } },
        merges: [{ startRow: 7, startColumn: 2, endRow: 7, endColumn: 3 }],
        internalLinks: [internalLink('A10', 'Sheet1', 'D1')],
    };
    const initial = view(1, [sheet('Sheet1', cells, { layout }), sheet('Inputs', [cell('A1', label)], { layout: {
        defaultColumnWidth: 9,
        validations: [{ ranges: [{ startRow: 1, startColumn: 2, endRow: 1, endColumn: 2 }],
            choices: ['East', 'West'], literalList: true, allowBlank: true }],
    } })]);
    const editor = await openWorkbookWithResponder(t, initial, () => undefined, { configureWindow: gridTextMeasurement });
    const at = address => editor.element('cell-' + address);
    const spill = address => at(address).classList.contains('spilled-text');
    assert.equal(at('A1').firstElementChild.style.width, 'calc(100% + 126px)');
    assert.equal(at('A2').firstElementChild.style.width, 'calc(100% + 126px)');
    assert.equal(at('A2').title, label);
    for (const address of ['A3', 'A4', 'A5', 'A6', 'A7', 'D8', 'A9', 'A10']) assert.equal(spill(address), false, address);
    assert.equal(at('A10').title, label + '\nGo to Sheet1!D1');
    assert.equal(at('A10').getAttribute('aria-keyshortcuts'), 'Enter');

    editor.select('B1');
    editor.shortcut('F2', {});
    assert.equal(spill('A1'), false);
    const input = editor.element('cell-editor');
    input.dispatchEvent(new input.ownerDocument.defaultView.KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    assert.equal(spill('A1'), true);
    editor.edit('B1', 'New value');
    assert.equal(spill('A1'), false);
    editor.element('undo').click();
    assert.equal(spill('A1'), true);
    editor.switchSheet('Inputs');
    assert.equal(at('B1').classList.contains('validated-input'), true);
    assert.equal(spill('A1'), false);
});

test('missing cells use row formatting before column formatting and physical cells use their own formatting', async t => {
    const percent = { numberFormat: 'percent', numberFormatId: 10 };
    const formats = {
        rowFormats: { 3: {}, 4: { numberFormat: 'currency', bold: true } },
        columnFormats: { 1: percent },
    };
    const physical = cell('A1', '0.25', { rawType: 'number' });
    const initial = view(1, [sheet('Sheet1', [physical], formats)]);
    const saved = view(2, [sheet('Sheet1', [
        physical, cell('A2', '0.25', { rawType: 'number', format: percent }),
    ], formats)]);
    const editor = await openWorkbook(t, initial, saved);
    for (const [address, numberFormat] of [['A1', 'general'], ['A2', 'percent'], ['A3', 'general'], ['A4', 'currency']]) {
        editor.select(address);
        assert.equal(editor.element('number-format').value, numberFormat, address);
    }
    assert.equal(editor.element('cell-A1').textContent, '0.25');
    assert.equal(editor.element('cell-A4').style.fontWeight, 'bold');

    editor.edit('A2', '0.25');
    assert.equal(editor.element('cell-A2').textContent, '25.00%');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A2', value: '0.25' }]);
    assert.equal(editor.element('cell-A2').textContent, '25.00%');
    assert.equal(editor.status(), 'Saved');
});

test('numeric formula results use the selected number format and numeric-looking text results stay text', async t => {
    const formula = (address, formula, resultType) => cell(address, '1', {
        formula, resultType, rawType: 'formula', calculated: true, format: { numberFormat: 'percent', numberFormatId: 10 },
    });
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [
        formula('A1', '=1', 'number'), formula('A2', '="1"', 'text'),
    ])]));
    assert.equal(editor.element('cell-A1').textContent, '100.00%');
    assert.equal(editor.element('cell-A1').classList.contains('numeric'), true);
    assert.equal(editor.element('cell-A2').textContent, '1');
    assert.equal(editor.element('cell-A2').classList.contains('numeric'), false);
    editor.select('A2');
    assert.equal(editor.value.value, '="1"');
});

test('custom code edits preserve the imported ID on undo and accept a saved preset on redo', async t => {
    const numberCode = '#,##0.00;[Red](#,##0.00);0.00';
    const initial = { numberCode, numberCodeEditable: true, numberFormatId: 164 };
    const custom = { numberFormat: 'custom' };
    const data = (version, format, appearance) => view(version, [sheet('Data', [
        cell('A1', '-1234.5', { rawType: 'formula', formula: '=-1234.5', calculated: true, resultType: 'number',
            format, appearanceId: 1 }),
    ], { layout: { appearances: { 1: appearance } } })]);
    const editor = await openWorkbook(t, data(1, custom, initial),
        data(2, { numberFormat: 'number', numberFormatId: 2 }), data(3, custom, initial));
    const { element } = editor;
    assert.equal(element('number-code').value, numberCode);
    assert.equal(element('number-format').disabled, false);
    assert.equal(element('group-digits').disabled, true);
    assert.equal(element('increase-decimal').disabled, true);
    editor.choose('number-format', 'general');
    assert.equal(element('cell-A1').textContent, '-1234.5');
    element('undo').click();
    assert.equal(element('cell-A1').textContent, '(1,234.50)');
    assert.equal(editor.status(), 'Saved');
    element('number-code').value = '0.00';
    element('apply-number-code').click();
    assert.equal(element('cell-A1').textContent, '-1234.50');
    assert.equal(element('cell-A1').firstElementChild.style.color, '');
    assert.equal(editor.value.value, '=-1234.5');
    const patch = { sheet: 'Data', address: 'A1', value: '', formatOnly: true };
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ ...patch, format: { ...custom, numberCode: '0.00' } }]);
    element('undo').click();
    assert.equal(element('cell-A1').textContent, '(1,234.50)');
    element('redo').click();
    assert.equal(element('number-format').value, 'number');
    assert.equal(editor.status(), 'Saved');
    element('undo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [{ ...patch, format: { ...custom, numberCode, numberFormatId: 164 } }]);
});

test('redo returns to the saved custom code and native border even when the server assigns new IDs', async t => {
    const numberCode = '0.0%;[Red](0.0%);0.0%';
    const borderTop = { style: 'dashed', color: '#334455', sourceId: 2, sourceFingerprint: 'd'.repeat(64) };
    const data = (version, saved) => view(version, [sheet('Data', [
        cell('A1', '0.5', { rawType: 'number', appearanceId: 1 }),
        cell('B1', '0.25', { rawType: 'number', appearanceId: saved ? 2 : 0,
            format: saved ? { numberFormat: 'custom' } : undefined }),
    ], { layout: { appearances: {
        1: { borderTop, top: '1px dashed #334455' },
        2: { borderTop: { ...borderTop, sourceId: 9 }, top: '1px dashed #334455',
            numberCode, numberCodeEditable: true, numberFormatId: 165 },
    } } })]);
    const editor = await openWorkbook(t, data(1, false), data(2, true));
    const { element } = editor;
    element('copy-cells').click();
    editor.select('B1');
    element('paste-formatting').click();
    element('number-code').value = numberCode;
    element('apply-number-code').click();
    assert.equal(element('cell-B1').textContent, '25.0%');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Data', address: 'B1', value: '', formatOnly: true,
        format: { borderTop, numberFormat: 'custom', numberCode } }]);
    element('undo').click();
    element('undo').click();
    assert.equal(element('cell-B1').style.borderTop, '');
    assert.equal(element('cell-B1').textContent, '0.25');
    element('redo').click();
    element('redo').click();
    assert.equal(element('cell-B1').style.borderTopStyle, 'dashed');
    assert.equal(element('cell-B1').textContent, '25.0%');
    assert.equal(editor.status(), 'Saved');
});

test('custom number codes and indent levels validate before changing a range', async t => {
    const editor = await openWorkbook(t, view(1, [sheet('Data', [
        cell('A1', '45292', { rawType: 'number' }), cell('A2', '45293', { rawType: 'number' }),
    ])]));
    const { element } = editor;
    editor.select('A1:A2');
    for (const code of ['', '0.000000000', '0;[Blue](0)', '[Red]0', '0;(0);(0)', '0;;0', '0;0;0;0',
        '0"\t"', '0"\u0085"', '0"' + 'x'.repeat(33) + '"', ('0"' + 'x'.repeat(30) + '";').repeat(2) + '0']) {
        element('number-code').value = code;
        element('apply-number-code').click();
        assert.equal(element('format-error').hidden, false, code);
        assert.equal(editor.status(), 'Saved');
    }
    for (const value of ['', '-1', '0.5', '251']) {
        element('cell-indent').value = value;
        element('apply-indent').click();
        assert.match(element('format-error').textContent, /0 to 250/);
        assert.equal(editor.status(), 'Saved');
    }
    for (const [code, display] of [['mmm', 'Jan'], ['dd mmm yyyy', '02 Jan 2024'], ['0" ; kg"', '45293 ; kg'],
        ['#,##0.00000000;[Red](0);0', '45,293.00000000']]) {
        element('number-code').value = code;
        element('apply-number-code').click();
        assert.equal(element('cell-A2').textContent, display);
        element('undo').click();
        assert.equal(editor.status(), 'Saved');
    }
    element('cell-indent').value = '250';
    element('apply-indent').click();
    assert.equal(element('cell-A2').style.paddingLeft, '750ch');
    element('undo').click();
    assert.equal(element('cell-A2').style.paddingLeft, '');
    assert.equal(editor.status(), 'Saved');
});

test('individual border and indent patches restore native source colors, clear missing sides and preserve other edges', async t => {
    const original = { style: 'thin', color: '#DAE5EB', sourceId: 4, sourceFingerprint: 'a'.repeat(64) };
    const replacement = { style: 'mediumDashDotDot', color: '#117733' };
    const before = { borderBottom: original, bottom: '1px solid #DAE5EB', indent: 1 };
    const after = { borderRight: replacement, right: '2px dashed #117733', indent: 0 };
    const data = (version, style) => view(version, [sheet('Data', [cell('A1', 'text', { appearanceId: 1 })], {
        layout: { appearances: { 1: { ...style, horizontal: 'right', left: '3px double #000000', borderLeft: { style: 'double' } } } }
    })]);
    const editor = await openWorkbook(t, data(1, before), data(2, after), data(3, before));
    const { element } = editor;
    const paint = () => element('cell-A1').style;
    assert.equal(element('border-style').value, 'thin');
    assert.equal(element('border-color').value, '#dae5eb');
    assert.equal(element('cell-indent').value, '1');
    assert.equal(paint().paddingRight, '3ch');
    element('cell-indent').value = '0';
    element('apply-indent').click();
    assert.equal(paint().paddingRight, '');
    editor.choose('border-style', 'none');
    element('apply-border').click();
    assert.equal(paint().borderBottom, '');
    editor.choose('border-edge', 'borderRight');
    editor.choose('border-style', replacement.style);
    editor.choose('border-color', replacement.color);
    element('apply-border').click();
    assert.equal(paint().borderRightStyle, 'dashed');
    assert.equal(paint().borderRightWidth, '2px');
    assert.equal(paint().borderLeftStyle, 'double');
    const patch = { sheet: 'Data', address: 'A1', value: '', formatOnly: true };
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ ...patch,
        format: { indent: 0, borderRight: replacement, borderBottom: { style: 'none' } } }]);
    for (let i = 0; i < 3; i++) element('undo').click();
    assert.equal(paint().borderRight, '');
    assert.equal(paint().borderBottomStyle, 'solid');
    assert.equal(paint().paddingRight, '3ch');
    for (let i = 0; i < 3; i++) element('redo').click();
    assert.equal(editor.status(), 'Saved');
    for (let i = 0; i < 3; i++) element('undo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [{ ...patch,
        format: { indent: 1, borderRight: { style: 'none' }, borderBottom: original } }]);
});

test('all native border styles keep their exact names even when they share the same CSS preview', async t => {
    const styles = ['thin', 'medium', 'thick', 'hair', 'double', 'dotted', 'dashed', 'dashDot', 'dashDotDot',
        'mediumDashed', 'mediumDashDot', 'mediumDashDotDot', 'slantDashDot'];
    const empty = view(1, [sheet('Data', [])]);
    const editor = await openWorkbook(t, empty, empty);
    const { element } = editor;
    editor.choose('border-edge', 'borderTop');
    const patches = styles.map((style, index) => {
        const address = 'A' + (index + 1);
        editor.select(address);
        editor.choose('border-style', style);
        editor.choose('border-color', '#204A61');
        element('apply-border').click();
        assert.ok(element('cell-' + address).style.borderTop, style);
        assert.equal(element('border-style').value, style);
        return { sheet: 'Data', address, value: '', formatOnly: true, format: { borderTop: { style, color: '#204A61' } } };
    });
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, patches);
});

test('undo restores the exact imported date format ID and redo recognizes the acknowledged percent preset', async t => {
    const date = { numberFormat: 'date', numberFormatId: 14 };
    const percent = { numberFormat: 'percent', numberFormatId: 10 };
    const formatted = (version, format) => view(version, [sheet('Sheet1', [
        cell('A1', '45292', { rawType: 'number', format: format === date ? 0 : format, appearanceId: 1 }),
        cell('B1', '45293', { rawType: 'number', format: format === date ? 0 : date, appearanceId: 2 }),
    ], {
        cellFormats: format === date ? [date] : undefined,
        layout: { appearances: { 1: { horizontal: 'left' }, 2: { horizontal: 'right' } } },
    })]);
    const editor = await openWorkbook(t, formatted(1, date), formatted(2, percent), formatted(3, date));
    const patch = { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true };

    assert.equal(editor.element('cell-A1').style.textAlign, 'left');
    assert.equal(editor.element('cell-B1').style.textAlign, 'right');
    editor.choose('number-format', 'percent');
    assert.equal(editor.element('cell-B1').textContent, '2024-01-02');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ ...patch, format: { numberFormat: 'percent' } }]);
    assert.equal(editor.status(), 'Saved');

    editor.element('undo').click();
    assert.equal(editor.element('cell-A1').textContent, '2024-01-01');
    editor.element('redo').click();
    assert.equal(editor.status(), 'Saved');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST']);

    editor.element('undo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [{ ...patch, format: date }]);
    assert.equal(editor.status(), 'Saved');
});

test('undo restores the original unsupported fill ID and fingerprint', async t => {
    const solid = { fill: '#FF0000' };
    const formatted = (version, format) => view(version, [sheet('Sheet1', [
        cell('A1', 'value', { format: format === unsupportedFill ? 0 : format }),
        cell('B1', 'same style', { format: format === unsupportedFill ? 0 : unsupportedFill }),
    ], { cellFormats: format === unsupportedFill ? [unsupportedFill] : undefined })]);
    const editor = await openWorkbook(t, formatted(1, unsupportedFill), formatted(2, {}),
        formatted(3, unsupportedFill), formatted(4, solid));
    const patch = { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true };
    const noFill = editor.element('no-fill');
    assert.equal(noFill.disabled, false);
    assert.match(editor.element('fill-color').getAttribute('aria-label'), /Unsupported fill/);
    assert.equal(editor.element('cell-A1').classList.contains('has-fill'), false);

    noFill.click();
    assert.equal(noFill.disabled, true);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ ...patch, format: { fill: 'none' } }]);

    editor.element('undo').click();
    assert.equal(noFill.disabled, false);
    editor.element('redo').click();
    assert.equal(noFill.disabled, true);
    assert.equal(editor.status(), 'Saved');

    editor.element('undo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [{ ...patch, format: unsupportedFill }]);

    editor.choose('fill-color', solid.fill);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[3].body.changes, [{ ...patch, format: solid }]);
    assert.equal(editor.element('cell-A1').style.getPropertyValue('--cell-fill'), solid.fill);
    assert.equal(editor.status(), 'Saved');
});

test('clearing an unsupported fill stops after a 409 when the peer changes the pattern at the same fill ID', async t => {
    const formatted = (version, format) => view(version, [sheet('Sheet1', [
        cell('A1', 'value', { format: 0 }), cell('B1', 'same style', { format: 0 }),
    ], { cellFormats: [format] })]);
    const peerFill = { ...unsupportedFill, fillFingerprint: 'b'.repeat(64) };
    const editor = await openWorkbook(t, formatted(1, unsupportedFill), conflict, formatted(2, peerFill), formatted(3, {}));
    editor.element('no-fill').click();
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true, format: { fill: 'none' } },
    ]);
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.equal(editor.status(), 'Reload required');
});

for (const [label, format, cellFormats] of [
    ['missing table', 0, undefined],
    ['invalid table', 0, {}],
    ['negative index', -1, [{ bold: true }]],
    ['fractional index', 0.5, [{ bold: true }]],
    ['out-of-range index', 1, [{ bold: true }]],
    ['null format', 0, [null]],
    ['negative decimals', { numberFormat: 'number', decimals: -1 }],
    ['fractional decimals', { numberFormat: 'percent', decimals: 0.5 }],
    ['too many decimals', { numberFormat: 'currency', decimals: 16 }],
    ['decimals on a date', { numberFormat: 'date', decimals: 0 }],
    ['currency on a number', { numberFormat: 'number', currency: 'USD' }],
    ['unknown currency', { numberFormat: 'currency', currency: 'XXX' }],
    ['lowercase currency', { numberFormat: 'currency', currency: 'usd' }],
    ['invalid format', 0, [{ fill: 'unsupported', fillId: 3 }]],
]) {
    test('workbook load rejects a cell format with ' + label, async t => {
        const initial = view(1, [sheet('Sheet1', [cell('A1', 'value', { format })], { cellFormats })]);
        const editor = await openWorkbookWithResponder(t, initial, () => undefined, { initialStatus: 'Load failed' });
        assert.equal(editor.notice(), 'The server returned invalid cell formatting.');
    });
}

test('formatting a protected range or more than 1,000 cells leaves the entire selection unchanged', async t => {
    const initial = view(1, [sheet('Sheet1', [
        cell('A1', 'editable'), cell('B1', 'protected', { readOnly: true }),
    ], { readOnlyRanges: [{ startRow: 2, startColumn: 1, endRow: 2, endColumn: 1 }] })]);
    const editor = await openWorkbook(t, initial);
    for (const selection of ['A1:B1', 'A1:A2']) {
        editor.select(selection);
        assert.equal(editor.element('bold').disabled, true);
        assert.equal(editor.element('fill-color').disabled, true);
        assert.equal(editor.element('number-format').disabled, true);
        for (const id of ['increase-decimal', 'decrease-decimal', 'currency-button', 'font-name-button', 'font-size-button'])
            assert.equal(editor.element(id).disabled, true, id);
        editor.shortcut('b');
        assert.equal(editor.element('cell-A1').style.fontWeight, '');
        assert.equal(editor.status(), 'Saved');
    }
    editor.select('C1:E500');
    assert.equal(editor.element('italic').disabled, false);
    editor.element('italic').click();
    assert.match(editor.notice(), /1,000 cell changes/);
    assert.equal(editor.element('cell-C1').style.fontStyle, '');
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.status(), 'Saved');
    assert.deepEqual(editor.methods(), ['GET']);
});

test('format-only batches count patch bytes without including large unchanged values', async t => {
    const cells = Array.from({ length: 9 }, (_, index) => cell('A' + (index + 1), 'a'.repeat(32767)));
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', cells)]),
        view(2, [sheet('Sheet1', cells.map(cell => ({ ...cell, format: { bold: true } })))]));
    editor.select('A1:A9');
    editor.element('bold').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, cells.map(({ address }) => ({
        sheet: 'Sheet1', address, value: '', formatOnly: true, format: { bold: true },
    })));
    assert.equal(editor.status(), 'Saved');
});

test('a custom number format stays out of patches for other properties', async t => {
    const custom = cell('A1', '123', { rawType: 'number', format: { numberFormat: 'custom' } });
    const initial = view(1, [sheet('Sheet1', [custom])]);
    const formatted = view(2, [sheet('Sheet1', [{ ...custom, format: { italic: true, numberFormat: 'custom' } }])]);
    const editor = await openWorkbook(t, initial, formatted);
    editor.element('italic').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true, format: { italic: true } },
    ]);
    assert.equal(editor.element('number-format').value, 'custom');
    assert.equal(editor.element('number-format').disabled, true);
    assert.equal(editor.status(), 'Saved');
});

test('a later format edit preserves the canonical value returned by an in-flight save', async t => {
    const post = Promise.withResolvers();
    const numeric = (value, format) => cell('A1', value, { rawType: 'number', format });
    const initial = view(1, [sheet('Sheet1', [numeric('42', { numberFormat: 'general' })])]);
    const canonical = view(2, [sheet('Sheet1', [numeric('123', { numberFormat: 'number', numberFormatId: 2 })])]);
    const bold = view(3, [sheet('Sheet1', [numeric('123', { numberFormat: 'number', numberFormatId: 2, bold: true })])]);
    const unbold = { ...canonical, version: 'v4' };
    const editor = await openWorkbook(t, initial, () => post.promise, bold, unbold);
    editor.edit('A1', '123.000');
    editor.choose('number-format', 'number');
    editor.autoSave();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '123.000', format: { numberFormat: 'number' } },
    ]);

    editor.element('bold').click();
    post.resolve(Response.json(canonical));
    await setImmediate();
    assert.equal(editor.value.value, '123');
    assert.equal(editor.element('cell-A1').textContent, '123.00');
    assert.equal(editor.element('cell-A1').style.fontWeight, 'bold');
    assert.equal(editor.status(), 'Unsaved changes');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true, format: { bold: true } },
    ]);

    editor.element('undo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[3].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true, format: { bold: false } },
    ]);
    assert.equal(editor.status(), 'Saved');
});

test('a format-only retry tolerates recalculation and saves a format undo made during the retry', async t => {
    const post = Promise.withResolvers();
    const formula = (value, format) => cell('A1', value, { formula: '=B1', rawType: 'formula', calculated: true, format });
    const initial = view(1, [sheet('Sheet1', [formula('1', null), cell('B1', '1')])]);
    const latest = view(2, [sheet('Sheet1', [formula('2', { bold: false }), cell('B1', '2')])]);
    const merged = view(3, [sheet('Sheet1', [formula('2', { bold: true }), cell('B1', '2')])]);
    const restored = { ...latest, version: 'v4' };
    const editor = await openWorkbook(t, initial, conflict, latest, () => post.promise, restored);
    editor.element('bold').click();
    editor.autoSave();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    const patch = { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true, format: { bold: true } };
    assert.deepEqual(editor.requests[1].body.changes, [patch]);
    assert.deepEqual(editor.requests[3].body.changes, [patch]);
    assert.equal(editor.element('cell-A1').textContent, '2');
    assert.equal(editor.value.value, '=B1');

    editor.element('undo').click();
    post.resolve(Response.json(merged));
    await setImmediate();
    assert.equal(editor.element('cell-A1').style.fontWeight, '');
    assert.equal(editor.status(), 'Unsaved changes');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[4].body.changes, [{ ...patch, format: { bold: false } }]);
    assert.equal(editor.status(), 'Saved');
});

test('a format-only save stops after a stale read finds a changed raw type', async t => {
    const initial = view(1, [sheet('Sheet1', [cell('A1', '42')])]);
    const latest = view(2, [sheet('Sheet1', [cell('A1', '42', { rawType: 'number' })])]);
    const editor = await openWorkbook(t, initial, conflict, latest);
    editor.element('bold').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.equal(editor.status(), 'Reload required');
    assert.equal(editor.value.value, '42');
    assert.equal(editor.element('cell-A1').style.fontWeight, 'bold');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
});

test('a legacy view without scope makes no recovery read', async t => {
    const editor = await openWorkbook(t, { ...base, mergeScope: undefined }, conflict);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST']);
    assert.equal(editor.value.value, 'local');
});

test('a workbook without a presence scope does not send presence requests', async t => {
    const editor = await openWorkbook(t, base);
    await editor.advance(10000);
    assert.deepEqual(editor.presenceRequests, []);
    assert.deepEqual(editor.methods(), ['GET']);
});

for (const [reason, responses, methods, message] of [
    ['unknown first outcome', [offline], ['GET', 'POST'], /may have saved/],
    ['second conflict', [conflict, fresh, conflict], ['GET', 'POST', 'GET', 'POST'], /Copy your changes/],
    ['unknown retry outcome', [conflict, fresh, offline], ['GET', 'POST', 'GET', 'POST'], /may have saved/],
]) {
    test('the editor sends no more requests after ' + reason, async t => {
        const editor = await openWorkbook(t, base, ...responses);
        editor.edit('A1', 'local');
        editor.save();
        await setImmediate();
        assert.equal(editor.status(), 'Reload required');
        assert.equal(editor.value.value, 'local');
        assert.match(editor.notice(), message);
        editor.edit('A1', 'still local');
        editor.autoSave();
        editor.save();
        await setImmediate();
        assert.deepEqual(editor.methods(), methods);
        assert.equal(editor.value.value, 'still local');
    });
}

test('an overlapping draft opened during the recovery read stays editable and blocks the retry', async t => {
    const get = Promise.withResolvers();
    const editor = await openWorkbook(t, base, conflict, () => get.promise);
    editor.edit('A1', 'local');
    editor.autoSave();
    await setImmediate();
    editor.edit('B1', 'unsaved draft', { draft: true });
    get.resolve(Response.json(fresh));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.equal(editor.status(), 'Reload required');
    assert.equal(editor.value.value, 'unsaved draft');
    assertSameNode(editor.value.ownerDocument.activeElement, editor.value);
    assert.equal(editor.element('cell-A1').textContent, 'local');
});

test('a draft opened during the retry starts from the fresh cell and survives completion', async t => {
    const post = Promise.withResolvers();
    const final = view(4, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'new draft based on peer')])]);
    const editor = await openWorkbook(t, base, conflict, fresh, () => post.promise, final);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    editor.select('B1');
    assert.equal(editor.value.value, 'peer');
    editor.edit('B1', 'new draft based on peer', { draft: true });
    post.resolve(Response.json(saved));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.equal(editor.status(), 'Unsaved changes');
    assert.equal(editor.value.value, 'new draft based on peer');
    assertSameNode(editor.value.ownerDocument.activeElement, editor.value);
    assert.equal(editor.element('cell-A1').textContent, 'local');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[4], {
        method: 'POST', token: 'token-3', body: { version: 'v3',
            changes: [{ sheet: 'Sheet1', address: 'B1', value: 'new draft based on peer' }] },
    });
    assert.equal(editor.status(), 'Saved');
});

test('the retry includes newer committed edits and omits edits undone during the reread', async t => {
    const get = Promise.withResolvers();
    const final = view(3, [sheet('Sheet1', [...fresh.sheets[0].cells, cell('C1', 'newer edit')])]);
    const editor = await openWorkbook(t, base, conflict, () => get.promise, final);
    editor.edit('A1', 'withdrawn edit');
    editor.save();
    await setImmediate();
    editor.element('undo').click();
    editor.edit('C1', 'newer edit');
    get.resolve(Response.json(fresh));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.deepEqual(editor.requests[3].body.changes, [{ sheet: 'Sheet1', address: 'C1', value: 'newer edit' }]);
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
});

test('a change committed during the reread blocks the retry if it overlaps a server edit', async t => {
    const get = Promise.withResolvers();
    const editor = await openWorkbook(t, base, conflict, () => get.promise);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    editor.edit('B1', 'newer edit');
    get.resolve(Response.json(fresh));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.equal(editor.status(), 'Reload required');
    assert.equal(editor.element('cell-A1').textContent, 'local');
    assert.equal(editor.element('cell-B1').textContent, 'newer edit');
});

test('an undo during the retry remains pending against the saved revision', async t => {
    const post = Promise.withResolvers();
    const restored = { ...fresh, version: 'v4' };
    const editor = await openWorkbook(t, base, conflict, fresh, () => post.promise, restored);
    editor.edit('A1', 'local');
    editor.autoSave();
    await setImmediate();
    editor.element('undo').click();
    post.resolve(Response.json(saved));
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.equal(editor.status(), 'Unsaved changes');
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[4], {
        method: 'POST', token: 'token-3', body: { version: 'v3',
            changes: [{ sheet: 'Sheet1', address: 'A1', value: 'original' }] },
    });
    assert.equal(editor.status(), 'Saved');
});

test('undo history cannot restore stale values on a newly refreshed cell', async t => {
    const firstSave = view(2, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'previous local')])]);
    const peerSave = { ...fresh, version: 'v3' };
    const mergedSave = { ...saved, version: 'v4' };
    const editor = await openWorkbook(t, base, firstSave, conflict, peerSave, mergedSave);
    editor.edit('B1', 'previous local');
    editor.save();
    await setImmediate();
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    assert.equal(editor.element('undo').disabled, false);
    editor.element('undo').click();
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('cell-A1').textContent, 'original');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
});

test('redo history cannot restore a value over a newly refreshed cell', async t => {
    const editor = await openWorkbook(t, base, conflict, fresh, saved);
    editor.edit('A1', 'local');
    editor.edit('B1', 'undone local change');
    editor.element('undo').click();
    assert.equal(editor.element('redo').disabled, false);
    editor.save();
    await setImmediate();
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.element('redo').disabled, true);
    assert.equal(editor.element('cell-B1').textContent, 'peer');
});

const scoped = data => ({ ...data, presenceScope: 'workbook-generation' });

for (const delayRead of [false, true]) {
    test(`a reconnect hold stops automatic conflict recovery with a delayed ${delayRead ? 'fresh GET' : '409'}`, async t => {
        const delayed = Promise.withResolvers();
        const latest = scoped(fresh);
        const merged = scoped(view(3, [sheet('Sheet1', [...saved.sheets[0].cells, cell('C1', 'offline edit')])]));
        const editor = await openWorkbookWithResponder(t, scoped(base), (request, index) => {
            if (index === 1) return delayRead ? conflict : () => delayed.promise;
            if (request.method === 'GET') return delayRead && index === 2 ? () => delayed.promise : latest;
            return request.body.version === latest.version ? merged : conflict;
        });
        const syncStatus = editor.value.ownerDocument.querySelector('.editor-sync-status');
        const local = { sheet: 'Sheet1', address: 'A1', value: 'local' };
        const offlineEdit = { sheet: 'Sheet1', address: 'C1', value: 'offline edit' };
        const firstPost = { method: 'POST', token: 'token-1', body: { version: 'v1', changes: [local] } };
        const posts = () => editor.requests.filter(request => request.method === 'POST');

        editor.edit('A1', 'local');
        await editor.advance(1500);
        assert.deepEqual(editor.methods(), delayRead ? ['GET', 'POST', 'GET'] : ['GET', 'POST']);
        assert.deepEqual(posts(), [firstPost]);
        editor.connection(false);
        editor.edit('C1', 'offline edit');
        editor.reportPeerVersion(latest.version);
        editor.connection(true);
        await setImmediate();
        assert.match(syncStatus.textContent, /use save/i);

        delayed.resolve(delayRead ? Response.json(latest) : conflict());
        await setImmediate();
        await editor.advance(1500);
        assert.deepEqual(posts(), [firstPost]);
        assert.match(syncStatus.textContent, /use save/i);
        assert.equal(editor.element('cell-A1').textContent, 'local');
        assert.equal(editor.element('cell-B1').textContent, 'before');
        assert.equal(editor.element('cell-C1').textContent, 'offline edit');

        const saveButton = editor.element('save');
        assert.equal(saveButton.disabled, false);
        saveButton.click();
        await setImmediate();
        assert.deepEqual(posts(), [firstPost, {
            method: 'POST', token: 'token-1', body: { version: 'v1', changes: [local, offlineEdit] },
        }, {
            method: 'POST', token: 'token-2', body: { version: 'v2', changes: [local, offlineEdit] },
        }]);
        assert.equal(editor.status(), 'Saved');
        assert.doesNotMatch(syncStatus.textContent, /use save/i);
        assert.equal(editor.element('cell-A1').textContent, 'local');
        assert.equal(editor.element('cell-B1').textContent, 'peer');
        assert.equal(editor.element('cell-C1').textContent, 'offline edit');
    });
}

test('a second reconnect hold requires another explicit Save after a delayed successful retry', async t => {
    const delayed = Promise.withResolvers();
    const latest = scoped(fresh);
    const committed = scoped(saved);
    const peer = scoped(view(4, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'peer again')])]));
    const merged = scoped(view(5, [sheet('Sheet1', [...peer.sheets[0].cells, cell('C1', 'offline edit')])]));
    let server = scoped(base);
    const editor = await openWorkbookWithResponder(t, server, request => {
        if (request.method === 'GET') return server;
        if (request.body.version !== server.version) return conflict;
        if (server === latest) {
            server = committed;
            return () => delayed.promise;
        }
        assert.equal(server, peer);
        server = merged;
        return server;
    });
    const syncStatus = editor.value.ownerDocument.querySelector('.editor-sync-status');
    const saveButton = editor.element('save');
    const posts = () => editor.requests.filter(request => request.method === 'POST');
    const local = { sheet: 'Sheet1', address: 'A1', value: 'local' };
    const offlineEdit = { sheet: 'Sheet1', address: 'C1', value: 'offline edit' };
    const firstSavePosts = [
        { method: 'POST', token: 'token-1', body: { version: 'v1', changes: [local] } },
        { method: 'POST', token: 'token-2', body: { version: 'v2', changes: [local] } },
    ];

    editor.connection(false);
    editor.edit('A1', 'local');
    server = latest;
    editor.reportPeerVersion(server.version);
    editor.connection(true);
    await setImmediate();
    assert.match(syncStatus.textContent, /use save/i);
    assert.deepEqual(editor.methods(), ['GET']);

    saveButton.click();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.deepEqual(posts(), firstSavePosts);
    assert.equal(server, committed);

    editor.connection(false);
    editor.edit('C1', 'offline edit');
    server = peer;
    editor.reportPeerVersion(server.version);
    editor.connection(true);
    await setImmediate();
    assert.match(syncStatus.textContent, /use save/i);

    delayed.resolve(Response.json(committed));
    await setImmediate();
    assert.deepEqual(posts(), firstSavePosts, 'the first Save must not post the second offline edit');
    await editor.advance(1500);
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    assert.match(syncStatus.textContent, /use save/i);
    assert.equal(editor.status(), 'Unsaved changes');
    assert.equal(editor.element('cell-C1').textContent, 'offline edit');

    saveButton.click();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST', 'POST', 'GET', 'POST']);
    assert.deepEqual(posts().slice(2), [
        { method: 'POST', token: 'token-3', body: { version: 'v3', changes: [offlineEdit] } },
        { method: 'POST', token: 'token-4', body: { version: 'v4', changes: [offlineEdit] } },
    ]);
    assert.equal(server, merged);
    assert.equal(editor.status(), 'Saved');
    assert.doesNotMatch(syncStatus.textContent, /use save/i);
    assert.equal(editor.element('cell-A1').textContent, 'local');
    assert.equal(editor.element('cell-B1').textContent, 'peer again');
    assert.equal(editor.element('cell-C1').textContent, 'offline edit');
});

test('the first heartbeat refreshes a workbook granted write access at the same version', async t => {
    const granted = scoped(base);
    const opened = { ...granted, canWrite: false, canEdit: false };
    const editor = await openWorkbook(t, opened, granted);

    assert.equal(editor.presenceRequests.length, 1);
    assert.deepEqual(editor.methods(), ['GET', 'GET']);
    assert.equal(editor.value.readOnly, false);
});

test('a clean peer refresh preserves the sheet, range, grid focus and scroll and clears history', async t => {
    const before = scoped(view(1, [...base.sheets, sheet('Sheet2', [cell('C9', 'before')])]));
    const localSave = scoped(view(2, [sheet('Sheet1', [cell('A1', 'local')]), before.sheets[1]]));
    const peerSave = scoped(view(3, [localSave.sheets[0], sheet('Sheet2', [cell('C9', 'peer')])]));
    const editor = await openWorkbook(t, before, localSave, peerSave);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    assert.equal(editor.element('undo').disabled, false);

    editor.switchSheet('Sheet2');
    editor.select('C9:D10');
    const grid = editor.element('grid');
    grid.scrollLeft = 126;
    grid.scrollTop = 112;
    editor.reportPeerVersion(peerSave.version);
    await editor.advance(5000);

    assert.deepEqual(editor.presenceRequests.at(-1), {
        path: '/api/workbooks/' + id + '/presence', method: 'POST', token: 'token-2',
    });
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    assert.ok(editor.readSignals[1] instanceof grid.ownerDocument.defaultView.AbortSignal);
    assert.equal(editor.element('sheets').querySelector('[aria-pressed="true"]').textContent, 'Sheet2');
    assert.equal(editor.element('address').value, 'C9:D10');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-C9');
    assert.equal(editor.element('cell-D10').getAttribute('aria-selected'), 'true');
    assertSameNode(grid.ownerDocument.activeElement, grid);
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], [126, 112]);
    assert.equal(editor.element('cell-C9').textContent, 'peer');
    assert.equal(editor.value.value, 'peer');
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('redo').disabled, true);
    assert.equal(editor.status(), 'Saved');
});

test('a peer refresh restores focus to a worksheet tab when sheets are reordered', async t => {
    const before = scoped(view(1, [...base.sheets, sheet('Sheet2', [])]));
    const peerSave = scoped(view(2, [before.sheets[1], before.sheets[0]]));
    const editor = await openWorkbook(t, before, peerSave);
    editor.switchSheet('Sheet2');
    const tabs = editor.element('sheets');
    tabs.lastElementChild.focus();
    editor.reportPeerVersion(peerSave.version);
    await editor.advance(5000);

    assert.equal(tabs.firstElementChild.textContent, 'Sheet2');
    assert.equal(tabs.firstElementChild.getAttribute('aria-pressed'), 'true');
    assertSameNode(tabs.ownerDocument.activeElement, tabs.firstElementChild);
    assert.deepEqual(editor.methods(), ['GET', 'GET']);
});

test('a peer version change leaves committed local edits pending', async t => {
    const editor = await openWorkbook(t, scoped(base), scoped(fresh));
    await editor.advance(4999);
    const previousPolls = editor.presenceRequests.length;
    editor.edit('A1', 'local');
    editor.reportPeerVersion(fresh.version);
    await editor.advance(1);

    assert.equal(editor.presenceRequests.length, previousPolls + 1);
    assert.deepEqual(editor.methods(), ['GET']);
    assert.equal(editor.element('cell-A1').textContent, 'local');
    assert.equal(editor.element('cell-B1').textContent, 'before');
    assert.equal(editor.status(), 'Unsaved changes');
});

for (const draft of [null, 'open draft']) {
    test('a peer refresh leaves ' + (draft ? 'an in-flight value bar draft' : 'a newly opened value bar') + ' intact', async t => {
        const get = Promise.withResolvers();
        const editor = await openWorkbook(t, scoped(base), () => get.promise);
        editor.reportPeerVersion(fresh.version);
        await editor.advance(5000);
        assert.deepEqual(editor.methods(), ['GET', 'GET']);

        if (draft) editor.edit('B1', draft, { draft: true });
        else {
            editor.select('B1');
            editor.value.focus();
        }
        get.resolve(Response.json(scoped(fresh)));
        await setImmediate();

        assertSameNode(editor.value.ownerDocument.activeElement, editor.value);
        assert.equal(editor.value.value, draft ?? 'before');
        assert.equal(editor.element('cell-B1').textContent, 'before');
        assert.equal(editor.status(), draft ? 'Unsaved changes' : 'Saved');
        assert.deepEqual(editor.methods(), ['GET', 'GET']);
    });
}

test('appearance edits are sparse, previewed, undoable and independent of shared formats and formulas', async t => {
    const appearance = { underline: true, strike: true, wrap: true, horizontal: 'right', vertical: 'top',
        fontName: 'Cambria', fontSize: 13.5 };
    const source = view(1, [sheet('Data', [
        cell('A1', '42', { formula: '=6*7', rawType: 'formula', calculated: true, resultType: 'number', format: 0, appearanceId: 1 }),
        cell('B1', 'text', { format: 0 }),
        cell('C1', 'locked', { readOnly: true }),
    ], { cellFormats: [{ bold: true }], layout: { appearances: { 1: appearance },
        rowAppearances: { 2: 1 }, columnAppearances: { 2: 1 } } })]);
    const editor = await openWorkbookWithResponder(t, source, () => source, {
        configureWindow(window) { window.CSS = { escape: name => name }; },
    });
    const { element } = editor;
    const label = element('cell-A1').firstElementChild;
    assert.equal(label.style.textDecorationLine, 'underline line-through');
    assert.equal(element('font-name').value, 'Cambria');
    assert.equal(element('font-size').value, '13.5');
    assert.equal(element('cell-A1').style.fontSize, '13.5pt');
    assert.equal(element('cell-A1').dataset.vertical, 'top');
    assert.equal(element('align-horizontal').value, 'right');
    assert.equal(element('cell-B1').style.textAlign, '');
    assert.equal(element('cell-B3').style.textAlign, 'right');
    assert.equal(element('cell-A2').style.textAlign, 'right');
    editor.select('A1:C1');
    for (const id of ['format-tools-button', 'wrap-text', 'underline', 'font-size', 'strike', 'align-horizontal'])
        assert.equal(element(id).disabled, true, id);
    editor.select('A1:B1');
    for (const id of ['wrap-text', 'underline', 'strike']) assert.equal(element(id).getAttribute('aria-pressed'), 'mixed');
    for (const id of ['font-name', 'font-size']) assert.equal(element(id).placeholder, 'Mixed');
    for (const id of ['align-horizontal', 'align-vertical']) assert.equal(element(id).value, 'mixed');
    assert.equal(editor.shortcut('u'), true);
    assert.equal(element('cell-B1').firstElementChild.style.textDecorationLine, 'underline');
    element('undo').click();
    assert.equal(element('cell-B1').firstElementChild.style.textDecorationLine, '');
    assert.equal(editor.status(), 'Saved');
    editor.select('A1');
    element('underline').click();
    assert.equal(label.style.textDecorationLine, 'line-through');
    element('strike').click();
    element('wrap-text').click();
    editor.choose('align-horizontal', 'general');
    editor.choose('align-vertical', 'bottom');
    editor.choose('font-name', '');
    editor.choose('font-size', '0');
    assert.equal(label.style.textDecorationLine, '');
    assert.equal(label.classList.contains('wrap'), false);
    assert.equal(element('cell-A1').style.textAlign, '');
    assert.equal(element('cell-A1').style.fontSize, '');
    assert.equal(element('cell-A1').dataset.vertical, 'bottom');
    assert.equal(editor.value.value, '=6*7');
    assert.equal(element('cell-A1').textContent, '42');
    for (let i = 0; i < 7; i++) element('undo').click();
    assert.equal(editor.status(), 'Saved');
    assert.equal(label.style.textDecorationLine, 'underline line-through');
    for (let i = 0; i < 7; i++) element('redo').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Data', address: 'A1', value: '', formatOnly: true,
        format: { underline: false, strike: false, wrap: false, horizontal: 'general', vertical: 'bottom', fontName: '', fontSize: 0 } }]);
});

test('font validation accepts decimal points and plain font names, rejects invalid choices and resets mixed ranges', async t => {
    const source = view(1, [sheet('Data', [])]);
    const editor = await openWorkbookWithResponder(t, source, () => source, {
        configureWindow(window) { window.CSS = { escape: name => name }; },
    });
    const { element } = editor;
    for (const size of ['0.1', '-1', '410']) {
        editor.choose('font-size', size);
        assert.match(editor.notice(), /1 to 409/);
    }
    editor.choose('font-name', 'Name;bad');
    assert.match(editor.notice(), /plain font name/);
    assert.equal(element('save').disabled, true);
    editor.choose('font-name', 'Georgia');
    editor.choose('font-size', '12.25');
    assert.equal(element('cell-A1').style.fontFamily, 'Georgia, serif');
    assert.equal(element('cell-A1').style.fontSize, '12.25pt');
    editor.select('A1:B2');
    element('reset-font-name').click();
    element('reset-font-size').click();
    assert.equal(editor.status(), 'Saved');
    editor.choose('font-name', 'Aptos');
    editor.choose('font-size', '409');
    assert.equal(element('cell-B2').style.fontSize, '409pt');
    assert.equal(element('cell-B2').style.fontFamily, 'Aptos, Carlito, sans-serif');
    editor.choose('font-size', '1');
    assert.equal(element('cell-A1').style.fontSize, '1pt');
});

test('font resets accept the inherited values returned by a save when history returns to that revision', async t => {
    const data = (revision, fontName, fontSize) => view(revision, [sheet('Data', [cell('A1', 'text', { appearanceId: 1 })],
        { layout: { appearances: { 0: { fontName: 'Calibri', fontSize: 11 }, 1: { fontName, fontSize } } } })]);
    const editor = await openWorkbookWithResponder(t, data(1, 'Cambria', 15), () => data(2, 'Calibri', 11), {
        configureWindow(window) { window.CSS = { escape: name => name }; },
    });
    const { element } = editor;
    element('reset-font-name').click();
    element('reset-font-size').click();
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes[0].format, { fontName: '', fontSize: 0 });
    assert.equal(element('font-name').value, 'Calibri');
    element('undo').click();
    element('undo').click();
    assert.equal(element('font-name').value, 'Cambria');
    assert.equal(element('font-size').value, '15');
    element('redo').click();
    element('redo').click();
    assert.equal(element('font-name').value, 'Calibri');
    assert.equal(element('font-size').value, '11');
    assert.equal(editor.status(), 'Saved');
});

test('decimal steps use displayed precision per cell, respect limits and keep formulas and text intact', async t => {
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [
        cell('A1', '1.50', { rawType: 'number' }),
        cell('A2', '0.125', { rawType: 'formula', formula: '=A1/12', resultType: 'number', calculated: true,
            format: { numberFormat: 'percent', numberFormatId: 9, decimals: 0 } }),
        cell('A3', '1.5', { format: { numberFormat: 'number', decimals: 15 } }),
        cell('A4', '45292', { rawType: 'number', format: { numberFormat: 'date', numberFormatId: 14 } }),
    ])]));
    const { element } = editor;
    editor.select('A3');
    assert.equal(element('increase-decimal').disabled, true);
    editor.select('A1:A4');
    assert.equal(element('increase-decimal').disabled, true);
    assert.equal(element('decrease-decimal').disabled, true);
    editor.select('A1:A3');
    assert.equal(element('increase-decimal').disabled, false);
    assert.equal(element('cell-A2').textContent, '13%');
    element('increase-decimal').click();
    assert.equal(element('cell-A1').textContent, '1.50');
    assert.equal(element('cell-A2').textContent, '12.5%');
    assert.equal(element('cell-A3').textContent, '1.5');
    editor.select('A2');
    assert.equal(editor.value.value, '=A1/12');
    element('decrease-decimal').click();
    assert.equal(element('cell-A2').textContent, '13%');
    assert.equal(element('decrease-decimal').disabled, true);
    element('undo').click();
    assert.equal(element('cell-A2').textContent, '12.5%');
    element('undo').click();
    assert.equal(element('cell-A1').textContent, '1.5');
    assert.equal(element('cell-A2').textContent, '13%');
    assert.equal(editor.status(), 'Saved');
});

test('a save assigns the acknowledged precision ID only to matching undo and redo snapshots', async t => {
    const original = { numberFormat: 'currency', currency: 'CAD', decimals: 1, numberFormatId: 164 };
    const formatted = (version, format) => view(version, [sheet('Sheet1', [
        cell('A1', '1.25', { rawType: 'number', format: 0 }),
    ], { cellFormats: [format] })]);
    const post = Promise.withResolvers();
    const editor = await openWorkbook(t, formatted(1, original), () => post.promise, formatted(3, original));
    const { element } = editor;
    element('increase-decimal').click();
    editor.autoSave();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes[0].format, { numberFormat: 'currency', currency: 'CAD', decimals: 2 });
    element('increase-decimal').click();
    post.resolve(Response.json(formatted(2, { numberFormat: 'currency', currency: 'CAD', numberFormatId: 165 })));
    await setImmediate();
    assert.equal(element('cell-A1').textContent, 'CAD 1.250');
    assert.equal(editor.status(), 'Unsaved changes');
    element('undo').click();
    assert.equal(element('cell-A1').textContent, 'CAD 1.25');
    assert.equal(editor.status(), 'Autosaved');
    element('redo').click();
    assert.equal(editor.status(), 'Unsaved changes');
    element('undo').click();
    element('undo').click();
    assert.equal(element('cell-A1').textContent, 'CAD 1.3');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[2].body.changes[0].format, original);
});
