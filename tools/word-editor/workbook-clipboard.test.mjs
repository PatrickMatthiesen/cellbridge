import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'editor-menu.js', 'workbook-client.js',
    'editor-session.js', 'workbook.js',
].map(readAsset));
const id = '19e24826-d120-4747-9e4b-c67676760c17';
const clipboardType = 'application/x-cellbridge-workbook-range';

function cell(address, value, options = {}) {
    return { address, value, formula: null, rawType: 'string', readOnly: false, ...options };
}

async function openWorkbook(t, cells, layout, { canEdit = true } = {}) {
    const url = '/api/workbooks/' + id;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    closeAfterTest(t, window);
    const { document, Event, KeyboardEvent } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} disconnect() {} };
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    window.Element.prototype.getClientRects = function () {
        return this.closest('[hidden], [inert]') ? [] : [new window.DOMRect(0, 0, 32, 32)];
    };
    const requests = [];
    const data = {
        name: 'Workbook', version: 'v1', csrfToken: 'token', canEdit, canWrite: canEdit,
        sheets: [{ name: 'Sheet1', cells, layout, readOnly: false, readOnlyRanges: [] }],
    };
    window.fetch = async (_, { body }) => {
        if (body) requests.push(JSON.parse(body));
        return Response.json(data);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('save-status').textContent, canEdit ? 'Saved' : 'View only', element('notice-text').textContent);
    function clipboard(type, contents = new Map(), handled = true, target = grid) {
        const event = new Event(type, { bubbles: true, cancelable: true });
        Object.defineProperty(event, 'clipboardData', { value: {
            types: [...contents.keys()],
            getData: format => contents.get(format) ?? '',
            setData: (format, value) => contents.set(format, value),
        } });
        target.dispatchEvent(event);
        assert.equal(event.defaultPrevented, handled);
        return contents;
    }
    return {
        window, element, grid, clipboard, requests,
        select(range) {
            const name = element('address');
            name.focus();
            name.value = range;
            name.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' }));
            assert.equal(element('address').value, range);
        },
        menu(label) {
            grid.dispatchEvent(new KeyboardEvent('keydown', { key: 'ContextMenu', bubbles: true, cancelable: true }));
            const item = [...document.querySelectorAll('[role="menuitem"]')]
                .find(item => item.getAttribute('aria-label') === label);
            assert.ok(item, label);
            return item;
        },
    };
}

test('body clipboard events copy formats only while the grid owns focus and no page text is selected', async t => {
    const page = await openWorkbook(t, [cell('A1', 'item', { format: { italic: true } })]);
    const { grid, element, clipboard, window: { document } } = page;
    grid.focus();
    const copied = clipboard('copy', new Map(), true, document.body);
    assert.ok(copied.get(clipboardType));
    page.select('B1');
    clipboard('paste', copied, true, document.body);
    assert.equal(element('cell-B1').style.fontStyle, 'italic');
    document.getSelection().selectAllChildren(element('cell-A1'));
    clipboard('copy', new Map(), false, document.body);
    document.getSelection().removeAllRanges();
    element('address').focus();
    clipboard('paste', copied, false, document.body);
    clipboard('copy', new Map(), false, element('address'));
});

test('a standard HTML clipboard can identify a local copy but cannot supply formatting or change its content', async t => {
    const page = await openWorkbook(t, [
        cell('A1', '<input> &\nmore', { format: { italic: true, color: '#334455', fill: '#FFEEAA' } }),
        cell('A2', 'next'),
    ]);
    page.select('A1:A2');
    const copied = page.clipboard('copy');
    const html = copied.get('text/html');
    assert.ok(html.includes('data-cellbridge-range="' + copied.get(clipboardType) + '"'));
    assert.ok(html.includes('&lt;input&gt; &amp;<br>more'));
    assert.ok(!html.includes('<input>'));
    copied.delete(clipboardType);
    copied.set('text/html', '<html><body>' + html.replace('font-style:italic', 'font-weight:bold') + '</body></html>');
    copied.set('text/plain', copied.get('text/plain').replaceAll('\r\n', '\n'));
    page.select('B1');
    page.clipboard('paste', copied);
    assert.equal(page.element('cell-B1').style.fontStyle, 'italic');
    assert.equal(page.element('cell-B1').style.fontWeight, '');
    assert.equal(page.element('cell-B2').textContent, 'next');
    page.select('C1');
    page.clipboard('paste', new Map([...copied, ['text/plain', 'changed']]));
    assert.equal(page.element('cell-C1').style.fontStyle, '');
    page.select('D1');
    page.clipboard('paste', new Map([...copied, ['text/html', '<table><tr><td>other</td></tr></table>']]));
    assert.equal(page.element('cell-D1').style.fontStyle, '');
});

test('native clipboard events paste draft formatting and clear old formatting in one undo', async t => {
    const date = { numberFormat: 'date', numberFormatId: 14 };
    const patternedFill = { fill: 'unsupported', fillId: 3, fillFingerprint: 'a'.repeat(64) };
    const sourceFormat = { italic: true, color: '#224466', ...date };
    const blankFormat = { fill: '#FFFF00' };
    const oldFormat = { bold: true, italic: true, color: '#112233', fill: '#FFFF00', numberFormat: 'percent', numberFormatId: 10 };
    const page = await openWorkbook(t, [
        cell('A1', '1', { formula: '=B6+$C$7', rawType: 'formula', format: sourceFormat }),
        cell('B1', '123', { format: patternedFill }),
        cell('A2', '', { rawType: 'blank', format: blankFormat }),
        cell('D3', 'before'),
        cell('E4', '', { rawType: 'blank', format: oldFormat }),
    ]);
    const { element, clipboard } = page;
    element('bold').click();
    page.select('A1:B2');
    const copied = clipboard('copy');
    assert.ok(copied.get(clipboardType));
    assert.equal(copied.get('text/plain'), '=B6+$C$7\t123\r\n\t');
    page.select('A1');
    element('bold').click();
    assert.equal(element('cell-A1').style.fontWeight, '');

    page.select('D3');
    clipboard('paste', copied);
    assert.equal(element('value').value, '=E8+$C$7');
    assert.equal(element('cell-D3').style.fontWeight, 'bold');
    assert.equal(element('cell-D3').style.fontStyle, 'italic');
    assert.equal(element('cell-E3').classList.contains('numeric'), false);
    assert.equal(element('cell-D4').style.getPropertyValue('--cell-fill'), '#FFFF00');
    assert.equal(element('cell-E4').style.fontWeight, '');
    assert.equal(element('cell-E4').classList.contains('has-fill'), false);

    element('undo').click();
    assert.equal(element('cell-D3').textContent, 'before');
    assert.equal(element('cell-D3').style.fontWeight, '');
    assert.equal(element('cell-D4').classList.contains('has-fill'), false);
    assert.equal(element('cell-E4').style.fontWeight, 'bold');
    assert.equal(element('cell-E4').classList.contains('has-fill'), true);
    element('redo').click();
    element('save').click();
    await setImmediate();
    assert.deepEqual(page.requests[0].changes, [
        { sheet: 'Sheet1', address: 'D3', value: '=E8+$C$7', formula: true, format: { bold: true, ...sourceFormat } },
        { sheet: 'Sheet1', address: 'E3', value: '123', literalType: 'string', format: patternedFill },
        { sheet: 'Sheet1', address: 'D4', value: '', formatOnly: true, format: blankFormat },
        { sheet: 'Sheet1', address: 'E4', value: '', formatOnly: true,
            format: { bold: false, italic: false, color: '#000000', fill: 'none', numberFormat: 'general' } },
    ]);
});

test('copying an entirely unformatted range still clears destination formats', async t => {
    const page = await openWorkbook(t, [
        cell('A1', 'plain'),
        cell('B1', 'original', { format: { bold: true } }),
        cell('B2', 'original', { format: { fill: '#FFFF00' } }),
    ]);
    page.select('A1:A2');
    const copied = page.clipboard('copy');
    assert.ok(copied.get(clipboardType));
    assert.equal(copied.get('text/plain'), 'plain\r\n');
    page.select('B1');
    page.clipboard('paste', copied);
    assert.equal(page.element('cell-B1').textContent, 'plain');
    assert.equal(page.element('cell-B1').style.fontWeight, '');
    assert.equal(page.element('cell-B2').textContent, '');
    assert.equal(page.element('cell-B2').classList.contains('has-fill'), false);
});

test('context Copy uses the native snapshot and Paste text and external clipboard data keep destination formatting', async t => {
    const page = await openWorkbook(t, [
        cell('A1', '1', { formula: '=B6', rawType: 'formula', format: { bold: true } }),
        cell('C1', 'original', { format: { italic: true } }),
        cell('D1', 'original', { format: { italic: true } }),
        cell('E1', 'original', { format: { italic: true } }),
        cell('F1', 'original', { format: { italic: true } }),
    ]);
    const { window, element, clipboard } = page;
    let copied;
    window.document.execCommand = command => {
        assert.equal(command, 'copy');
        assertSameNode(window.document.activeElement, page.grid);
        copied = clipboard('copy');
        return true;
    };
    page.menu('Copy').click();
    assert.ok(copied.get(clipboardType));
    page.select('B1');
    clipboard('paste', copied);
    assert.equal(element('value').value, '=C6');
    assert.equal(element('cell-B1').style.fontWeight, 'bold');

    page.select('B2');
    page.menu('Paste copied cells').click();
    assert.equal(element('value').value, '=C7');
    assert.equal(element('cell-B2').style.fontWeight, 'bold');

    page.select('C1');
    clipboard('paste', new Map([['text/plain', '=B6'], ['text/html', '<b>=B6</b>'], [clipboardType, 'foreign']]));
    page.select('D1');
    clipboard('paste', new Map([...copied, ['text/plain', '=A9']]));
    page.select('E1');
    Object.defineProperty(window.navigator, 'clipboard', { value: { readText: async () => copied.get('text/plain') } });
    page.menu('Paste text').click();
    await setImmediate();
    page.select('F1');
    clipboard('paste', new Map([['text/plain', copied.get('text/plain')]]));
    for (const [address, value] of [['C1', '=B6'], ['D1', '=A9'], ['E1', '=B6'], ['F1', '=B6']]) {
        assert.equal(element('cell-' + address).textContent, value);
        assert.equal(element('cell-' + address).style.fontWeight, '');
        assert.equal(element('cell-' + address).style.fontStyle, 'italic');
    }
    element('save').click();
    await setImmediate();
    assert.deepEqual(page.requests[0].changes, [
        { sheet: 'Sheet1', address: 'B1', value: '=C6', formula: true, format: { bold: true } },
        { sheet: 'Sheet1', address: 'B2', value: '=C7', formula: true, format: { bold: true } },
        { sheet: 'Sheet1', address: 'C1', value: '=B6' },
        { sheet: 'Sheet1', address: 'D1', value: '=A9' },
        { sheet: 'Sheet1', address: 'E1', value: '=B6' },
        { sheet: 'Sheet1', address: 'F1', value: '=B6' },
    ]);
});

test('internal paste validates values atomically, preserves validated formats and skips read-only cells', async t => {
    const number = (address, value) => cell(address, value, { rawType: 'number', format: { bold: true }, readOnly: true });
    const range = column => ({ startRow: 4, endRow: 4, startColumn: column, endColumn: column });
    const page = await openWorkbook(t, [
        number('A1', '2'), number('B1', '7'),
        number('A2', '3'), number('B2', '2'), number('C2', '4'),
        cell('D4', '6', { rawType: 'number' }),
        cell('E4', '1', { rawType: 'number', format: { italic: true } }),
        cell('F4', 'locked', { readOnly: true }),
    ], { validations: [
        { ranges: [range(4)], minimum: 1, maximum: 9, allowBlank: false },
        { ranges: [range(5)], minimum: 1, maximum: 3, allowBlank: false },
    ] });
    const { element, clipboard } = page;
    page.select('A1:B1');
    const invalid = clipboard('copy');
    page.select('C4');
    assert.equal(element('paste-formatting').disabled, false);
    page.select('D4');
    assert.equal(element('paste-formatting').disabled, true);
    clipboard('paste', invalid);
    assert.match(element('notice-text').textContent, /^E4: Enter a whole number between 1 and 3/);
    assert.equal(element('cell-D4').textContent, '6');
    assert.equal(element('cell-D4').style.fontWeight, '');
    assert.equal(element('undo').disabled, true);

    page.select('A2:C2');
    const valid = clipboard('copy');
    page.select('D4');
    clipboard('paste', valid);
    assert.equal(element('notice-text').textContent, 'Skipped 1 read-only cell.');
    element('save').click();
    await setImmediate();
    assert.deepEqual(page.requests[0].changes, [
        { sheet: 'Sheet1', address: 'D4', value: '3' },
        { sheet: 'Sheet1', address: 'E4', value: '2' },
    ]);
});

test('custom number formats stay in place and view-only workbooks cannot paste', async t => {
    const custom = { numberFormat: 'custom' };
    const percent = { numberFormat: 'percent', numberFormatId: 10 };
    const cells = [
        cell('A1', 'first', { format: { bold: true, ...custom } }),
        cell('B1', 'second', { format: { italic: true, ...percent } }),
        cell('A2', 'old', { format: percent }),
        cell('B2', 'old', { format: custom }),
    ];
    const page = await openWorkbook(t, cells);
    page.select('A1:B1');
    const copied = page.clipboard('copy');
    page.select('A2');
    page.clipboard('paste', copied);
    page.element('save').click();
    await setImmediate();
    assert.deepEqual(page.requests[0].changes, [
        { sheet: 'Sheet1', address: 'A2', value: 'first', format: { bold: true } },
        { sheet: 'Sheet1', address: 'B2', value: 'second', format: { italic: true } },
    ]);

    const view = await openWorkbook(t, cells, undefined, { canEdit: false });
    const viewCopy = view.clipboard('copy');
    view.select('A2');
    view.clipboard('paste', viewCopy, false);
    assert.equal(view.element('cell-A2').textContent, 'old');
    assert.equal(view.element('undo').disabled, true);
});

test('toolbar Copy and Paste values snapshot calculated results and keep number formats and numeric text', async t => {
    const page = await openWorkbook(t, [
        cell('A1', '14', { formula: '=7*2', rawType: 'formula', calculated: true, resultType: 'number', format: { bold: true } }),
        cell('A2', '123', { formula: '="123"', rawType: 'formula', calculated: true, resultType: 'text' }),
        cell('A3', '=SUM(A1)', { rawType: 'string' }),
        cell('B1', 'before', { format: { italic: true } }),
        cell('B2', 'original', { format: { numberFormat: 'date', numberFormatId: 14 } }),
    ]);
    const { element, window } = page;
    assert.equal(element('paste-values').disabled, true);
    assert.equal(element('paste-formatting').disabled, true);
    page.select('A1:A3');
    window.document.execCommand = () => { page.clipboard('copy'); return true; };
    element('copy-cells').click();
    page.select('B1');
    element('paste-tools-button').click();
    assert.equal(element('paste-tools').hidden, false);
    assert.equal(element('paste-source').textContent, 'Sheet1!A1:A3');
    element('paste-values').click();
    await setImmediate();
    assert.equal(element('paste-tools').hidden, true);
    assert.equal(element('cell-B1').style.fontStyle, 'italic');
    assert.equal(element('cell-B1').style.fontWeight, '');
    assert.equal(element('cell-B1').textContent, '14');
    assert.equal(element('cell-B2').textContent, '123');
    assert.equal(element('cell-B3').textContent, '=SUM(A1)');
    element('undo').click();
    assert.equal(element('cell-B1').textContent, 'before');
    element('redo').click();
    element('save').click();
    await setImmediate();
    assert.deepEqual(page.requests[0].changes, [
        { sheet: 'Sheet1', address: 'B1', value: '14' },
        { sheet: 'Sheet1', address: 'B2', value: '123', literalType: 'string' },
        { sheet: 'Sheet1', address: 'B3', value: '=SUM(A1)' },
    ]);
});

test('Transpose swaps an overlapping rectangle once and moves each formula from its own source cell', async t => {
    const page = await openWorkbook(t, [
        cell('A1', 'Start'), cell('B1', '7', { formula: '=B5+$A$1+B$2+$C6', rawType: 'formula', format: { italic: true } }),
        cell('C1', 'End'), cell('A2', '1', { rawType: 'number' }), cell('B2', '2'), cell('C2', '123'),
    ]);
    const { element } = page;
    page.select('A1:C2');
    page.clipboard('copy');
    page.select('C2');
    page.menu('Transpose').click();
    assert.equal(element('address').value, 'C2:D4');
    assert.equal(element('cell-C2').textContent, 'Start');
    assert.equal(element('cell-D2').textContent, '1');
    assert.equal(element('cell-C3').style.fontStyle, 'italic');
    assert.equal(element('cell-C4').textContent, 'End');
    assert.equal(element('cell-D4').textContent, '123');
    element('undo').click();
    assert.equal(element('cell-C2').textContent, '123');
    assert.equal(element('cell-D4').textContent, '');
    element('redo').click();
    element('save').click();
    await setImmediate();
    const changes = page.requests[0].changes;
    assert.equal(changes.find(change => change.address === 'C3').value, '=C7+$A$1+C$2+$C8');
    assert.equal(changes.find(change => change.address === 'D4').literalType, 'string');
});

test('Transpose checks the swapped dimensions before writing any cells', async t => {
    const page = await openWorkbook(t, [cell('A1', 'one'), cell('A2', 'two')]);
    page.select('A1:A2');
    page.clipboard('copy');
    page.select('DX1');
    page.element('paste-transpose').click();
    assert.match(page.window.document.body.textContent, /pasted range must fit/);
    assert.ok(page.element('undo').disabled);
});

test('Paste formatting uses the appearance and draft without moving a formula or changing protected cells', async t => {
    const style = { underline: true, horizontal: 'center', vertical: 'center', wrap: true, fontSize: 14 };
    const page = await openWorkbook(t, [
        cell('A1', '3', { formula: '=DX10000', rawType: 'formula', appearanceId: 1 }),
        cell('A2', 'second', { appearanceId: 1 }),
        cell('B1', '2', { formula: '=1+1', rawType: 'formula', calculated: true, resultType: 'number' }),
        cell('B2', 'locked', { readOnly: true }),
    ], { appearances: { 1: style } });
    const { element } = page;
    element('strike').click();
    page.select('A1:A2');
    const copied = page.clipboard('copy');
    assert.match(copied.get('text/html'), /text-decoration:underline line-through/);
    page.select('B1');
    page.menu('Paste formatting').click();
    assert.equal(element('value').value, '=1+1');
    assert.equal(element('cell-B1').textContent, '2');
    assert.equal(element('cell-B1').firstElementChild.style.textDecorationLine, 'underline line-through');
    assert.equal(element('cell-B2').firstElementChild.style.textDecorationLine, '');
    assert.match(element('notice-text').textContent, /Skipped 1 read-only cell/);
    element('undo').click();
    assert.equal(element('cell-B1').style.fontSize, '');
    element('redo').click();
    assert.equal(element('cell-B1').style.fontSize, '14pt');
    element('save').click();
    await setImmediate();
    assert.deepEqual(page.requests[0].changes, [
        { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true, format: { strike: true } },
        { sheet: 'Sheet1', address: 'B1', value: '', formatOnly: true, format: { ...style, strike: true } },
    ]);
});

test('Paste values rejects stale results atomically and external copies invalidate the local range', async t => {
    const page = await openWorkbook(t, [
        cell('A1', 'ok'),
        cell('A2', 'old', { formula: '=UNSUPPORTED()', rawType: 'formula', calculated: false, resultType: 'text' }),
        cell('B1', 'keep'),
    ]);
    const { element, clipboard } = page;
    page.select('A1:A2');
    clipboard('copy');
    page.select('B1');
    page.menu('Paste values').click();
    assert.match(element('notice-text').textContent, /no current result/);
    assert.equal(element('cell-B1').textContent, 'keep');
    assert.equal(element('undo').disabled, true);
    clipboard('copy', new Map(), false, element('value'));
    assert.equal(element('paste-formatting').disabled, true);
    assert.equal(page.menu('Paste values').getAttribute('aria-disabled'), 'true');
    page.window.CellBridgeMenu.close();
    clipboard('copy');
    clipboard('paste', new Map([['text/plain', 'external']]));
    assert.equal(element('paste-values').disabled, true);
    assert.equal(element('paste-cells').disabled, true);
});

test('font controls commit on Enter, discard on Escape and ignore a late change from a previous selection', async t => {
    const page = await openWorkbook(t, [cell('A1', 'first'), cell('B1', 'second')]);
    const { element, window } = page;
    const size = element('font-size');
    const type = value => {
        size.value = value;
        size.dispatchEvent(new window.Event('input', { bubbles: true }));
    };
    const key = key => size.dispatchEvent(new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
    for (const id of ['font-name', 'font-size', 'align-left'])
        assert.ok(element(id).closest('.editor-toolstrip'), id);
    size.focus();
    type('16.5');
    key('Enter');
    assert.equal(element('cell-A1').style.fontSize, '16.5pt');
    type('23');
    key('Escape');
    assert.equal(element('format-tools').hidden, true);
    assert.equal(size.value, '16.5');
    size.focus();
    type('25');
    page.select('B1');
    size.value = '25';
    size.dispatchEvent(new window.Event('change', { bubbles: true }));
    assert.equal(element('cell-B1').style.fontSize, '');
    assert.equal(element('cell-A1').style.fontSize, '16.5pt');
    key('Escape');
});

test('Home alignment and percent buttons share the format controls and honor mixed selections', async t => {
    const page = await openWorkbook(t, [cell('A1', '0.5', { rawType: 'number' }), cell('B1', 'Other')]);
    const { element } = page;
    element('align-right').click();
    element('align-top').click();
    element('percent-style').click();
    assert.equal(element('align-horizontal').value, 'right');
    assert.equal(element('align-vertical').value, 'top');
    assert.equal(element('number-format').value, 'percent');
    assert.match(element('cell-A1').textContent, /^50(\.0+)?%$/);
    for (const id of ['align-right', 'align-top', 'percent-style'])
        assert.equal(element(id).getAttribute('aria-pressed'), 'true');
    page.select('A1:B1');
    for (const id of ['align-right', 'align-top', 'percent-style'])
        assert.equal(element(id).getAttribute('aria-pressed'), 'mixed');
    element('align-center').click();
    for (const id of ['cell-A1', 'cell-B1']) assert.equal(element(id).style.textAlign, 'center');
    element('align-center').click();
    assert.equal(element('align-horizontal').value, 'general');
    element('undo').click();
    assert.equal(element('align-center').getAttribute('aria-pressed'), 'true');
});

test('native paste and toolbar Paste formatting transfer all editable appearance fields', async t => {
    const page = await openWorkbook(t, [cell('A1', 'example'), cell('B1', 'keep')]);
    const { window, element } = page;
    window.CSS = { escape: name => name };
    const change = (id, value) => {
        element(id).value = value;
        element(id).dispatchEvent(new window.Event('change', { bubbles: true }));
    };
    change('font-name', 'Georgia');
    change('font-size', '12.5');
    change('align-horizontal', 'justify');
    change('align-vertical', 'center');
    for (const id of ['underline', 'strike', 'wrap-text']) element(id).click();
    const snapshot = page.clipboard('copy');
    page.select('B1');
    element('paste-tools-button').click();
    element('paste-formatting').click();
    page.select('C1');
    page.clipboard('paste', snapshot);
    assert.equal(element('cell-B1').textContent, 'keep');
    assert.equal(element('cell-C1').textContent, 'example');
    for (const id of ['cell-B1', 'cell-C1']) {
        const node = element(id);
        assert.equal(node.style.fontFamily, 'Georgia, serif');
        assert.equal(node.style.fontSize, '12.5pt');
        assert.equal(node.style.textAlign, 'justify');
        assert.equal(node.dataset.vertical, 'center');
        assert.equal(node.firstElementChild.classList.contains('wrap'), true);
        assert.equal(node.firstElementChild.style.textDecorationLine, 'underline line-through');
    }
});

test('the Format panel opens from Custom, cancels with Escape and applies codes and indents with Enter', async t => {
    const page = await openWorkbook(t, [cell('A1', '-0.25', { rawType: 'number' })]);
    const { grid, element, window } = page;
    const key = (node, key) => node.dispatchEvent(new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
    const code = element('number-code');
    const trigger = element('format-tools-button');
    element('number-format').value = 'edit-custom';
    element('number-format').dispatchEvent(new window.Event('change', { bubbles: true }));
    assert.equal(element('format-tools').hidden, false);
    assertSameNode(window.document.activeElement, code);
    code.value = 'mmm';
    key(code, 'Escape');
    assertSameNode(window.document.activeElement, trigger);
    key(trigger, 'ArrowDown');
    assert.equal(code.value, '');
    code.value = '0.0%;[Red](0.0%);0.0%';
    key(code, 'Enter');
    await setImmediate();
    assert.equal(element('cell-A1').textContent, '(25.0%)');
    assert.equal(element('format-tools').hidden, true);
    assertSameNode(window.document.activeElement, grid);
    trigger.click();
    const indent = element('cell-indent');
    indent.focus();
    indent.value = '2';
    key(indent, 'Enter');
    await setImmediate();
    assert.equal(element('cell-A1').style.paddingLeft, '6ch');
    assertSameNode(window.document.activeElement, grid);
    page.clipboard('copy');
    page.select('B1');
    element('paste-formatting').click();
    assert.equal(element('number-code').value, '0.0%;[Red](0.0%);0.0%');
    assert.equal(element('cell-B1').style.paddingLeft, '6ch');
    assert.equal(element('cell-B1').textContent, '');
});

test('Paste formatting copies supported codes, indents and native edges while preserving read-only properties', async t => {
    const numberCode = '#,##0.0;[Red](#,##0.0);0.0';
    const format = { numberFormat: 'custom' };
    const borderBottom = { style: 'thin', color: '#B4CCE7', sourceId: 7, sourceFingerprint: 'b'.repeat(64) };
    const left = '1px dotted #222222';
    const page = await openWorkbook(t, [
        cell('A1', '1234', { format, appearanceId: 1, rawType: 'number' }),
        cell('B1', '-1234', { formula: '=-1234', calculated: true, rawType: 'formula', resultType: 'number', appearanceId: 2 }),
        cell('C1', '2', { format, appearanceId: 3, rawType: 'number' }),
    ], { appearances: {
        1: { numberCode, numberCodeEditable: true, numberFormatId: 167, indent: 1, borderBottom,
            bottom: '1px solid #B4CCE7', borderTop: { style: 'unsupported' } },
        2: { borderLeft: { style: 'dotted', color: '#222222' }, left, borderTop: { style: 'double' }, top: '3px double #000000' },
        3: { numberCode: '[Blue]0', borderLeft: { style: 'unsupported' }, left },
    } });
    const { element } = page;
    page.select('A1:C1');
    assert.equal(element('number-code').disabled, true);
    assert.equal(element('number-format').disabled, true);
    assert.equal(element('cell-indent').placeholder, 'Mixed');
    assert.equal(element('border-style').value, 'mixed');
    element('border-edge').value = 'borderLeft';
    element('border-edge').dispatchEvent(new page.window.Event('change'));
    assert.equal(element('border-style').value, 'unsupported');
    assert.equal(element('apply-border').disabled, true);
    assert.equal(page.window.document.querySelector('[data-structure-command="border"]').disabled, true);
    page.select('A1');
    page.clipboard('copy');
    page.select('B1');
    element('paste-formatting').click();
    assert.equal(element('cell-B1').textContent, '(1,234.0)');
    assert.equal(element('cell-B1').style.paddingLeft, '3ch');
    assert.equal(element('cell-B1').style.borderTopStyle, 'double');
    assert.equal(element('cell-B1').style.borderBottomStyle, 'solid');
    assert.equal(element('cell-B1').style.borderLeft, '');
    assert.equal(element('value').value, '=-1234');
    element('undo').click();
    assert.equal(element('cell-B1').textContent, '-1234');
    assert.equal(element('cell-B1').style.borderBottom, '');
    assert.equal(element('cell-B1').style.borderLeftStyle, 'dotted');
    element('redo').click();
    page.select('C1');
    element('paste-formatting').click();
    assert.equal(element('cell-C1').style.borderLeftStyle, 'dotted');
    assert.equal(element('number-format').disabled, true);
    element('save').click();
    await setImmediate();
    const patch = { sheet: 'Sheet1', value: '', formatOnly: true };
    assert.deepEqual(page.requests[0].changes, [
        { ...patch, address: 'B1', format: { ...format, numberCode, numberFormatId: 167, indent: 1,
            borderBottom, borderLeft: { style: 'none' } } },
        { ...patch, address: 'C1', format: { indent: 1, borderBottom } },
    ]);
});

test('font menus and Format actions close after selection and restore grid focus', async t => {
    const { grid, element, window } = await openWorkbook(t, [cell('A1', 'Hello')]);
    window.CSS = { escape: name => name };
    for (const [id, label, expected] of [['font-name', 'Georgia', 'Georgia'], ['font-size', '14 pt', '14']]) {
        const button = element(id + '-button');
        button.focus();
        button.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true, cancelable: true }));
        const menu = element(id + '-menu');
        assert.equal(button.getAttribute('aria-expanded'), 'true');
        menu.querySelector('[aria-label="' + label + '"]').click();
        assert.equal(button.getAttribute('aria-expanded'), 'false');
        assert.equal(element(id).value, expected);
        assertSameNode(window.document.activeElement, grid);
    }
    element('strike').click();
    assert.equal(element('strike').getAttribute('aria-pressed'), 'true');
    for (const id of ['align-vertical', 'reset-font-name', 'reset-font-size']) {
        element('format-tools-button').click();
        assert.equal(element('format-tools').hidden, false);
        if (id === 'align-vertical') {
            element(id).value = 'top';
            element(id).dispatchEvent(new window.Event('change', { bubbles: true }));
        } else element(id).click();
        await setImmediate();
        assert.equal(element('format-tools').hidden, true);
        assertSameNode(window.document.activeElement, grid);
    }
    assert.equal(element('cell-A1').dataset.vertical, 'top');
    assert.equal(element('cell-A1').style.fontFamily, '');
    assert.equal(element('cell-A1').style.fontSize, '');
    element('editor-tab-view').click();
    window.document.querySelector('[data-command-ref="extend"]').click();
    await setImmediate();
    assert.equal(element('view-tools').hidden, false);
    assert.equal(element('extend').getAttribute('aria-pressed'), 'true');
    assertSameNode(window.document.activeElement, grid);
});

test('Paste and fill works without copied cells and returns focus to the grid', async t => {
    const page = await openWorkbook(t, [cell('A1', 'Hello')]);
    const { grid, element, window } = page;
    for (const [range, id, key, destination] of [
        ['A1:A2', 'fill-down', 'Control+d', 'A2'],
        ['A1:B1', 'fill-right', 'Control+r', 'B1'],
    ]) {
        page.select(range);
        element('paste-tools-button').click();
        const button = element(id);
        assertSameNode(button.closest('.editor-tool-panel'), element('paste-tools'));
        assert.equal(button.getAttribute('aria-keyshortcuts'), key);
        button.click();
        await Promise.resolve();
        assert.equal(element('paste-tools').hidden, true);
        assertSameNode(window.document.activeElement, grid);
        assert.equal(element('cell-' + destination).textContent, 'Hello');
    }
});

test('currency menu preserves precision and formatting paste restores the exact source preset', async t => {
    const source = { numberFormat: 'currency', currency: 'DKK', decimals: 0, numberFormatId: 167 };
    const page = await openWorkbook(t, [
        cell('A1', '-1234.5', { rawType: 'number', format: source }),
        cell('B1', '2.75', { rawType: 'number', format: { numberFormat: 'currency', currency: 'EUR' } }),
        cell('C1', '4.75', { rawType: 'number', format: { numberFormat: 'custom' } }),
    ]);
    const { grid, window, element } = page;
    const button = element('currency-button');
    assert.equal(element('cell-A1').textContent, '-DKK 1,235');
    assert.equal(element('decrease-decimal').disabled, true);
    page.select('A1:B1');
    assert.equal(element('currency-code').textContent, 'Mixed');
    page.select('A1');
    const copy = page.clipboard('copy');
    button.click();
    assert.equal(element('currency-menu').querySelectorAll('[role=menuitem]').length, 12);
    element('currency-menu').querySelector('[aria-label^="EUR"]').click();
    assertSameNode(window.document.activeElement, grid);
    assert.equal(button.getAttribute('aria-expanded'), 'false');
    assert.equal(element('currency-code').textContent, 'EUR');
    assert.equal(element('cell-A1').textContent, '-€1,235');
    element('increase-decimal').click();
    assert.equal(element('cell-A1').textContent, '-€1,234.5');
    assert.equal(element('value').value, '-1234.5');
    page.select('B1');
    element('paste-tools-button').click();
    element('paste-formatting').click();
    assert.equal(element('cell-B1').textContent, 'DKK 3');
    element('undo').click();
    assert.equal(element('cell-B1').textContent, '€2.75');
    element('redo').click();
    page.select('C1');
    assert.equal(button.disabled, true);
    assert.equal(element('increase-decimal').disabled, true);
    page.clipboard('paste', copy);
    assert.equal(element('number-format').value, 'custom');
    assert.equal(element('cell-C1').textContent, '-1234.5');
    element('save').click();
    await setImmediate();
    assert.deepEqual(page.requests[0].changes.map(change => change.format), [
        { numberFormat: 'currency', currency: 'EUR', decimals: 1 }, source, undefined
    ]);
});

test('grouped presets follow copied format IDs and keep grouping during precision changes', async t => {
    const source = { numberFormat: 'number', numberFormatId: 3, decimals: 0 };
    const page = await openWorkbook(t, [
        cell('A1', '1234.5', { rawType: 'number', format: source, appearanceId: 1 }),
        cell('B1', '2100.25', { rawType: 'number' }),
    ], { appearances: { 1: { numberCode: '#,##0' } } });
    const { element } = page;
    assert.equal(element('cell-A1').textContent, '1,235');
    page.grid.focus();
    page.clipboard('copy');
    page.select('B1');
    element('paste-tools-button').click();
    element('paste-formatting').click();
    assert.equal(element('cell-B1').textContent, '2,100');
    page.select('A1');
    element('increase-decimal').click();
    assert.equal(element('cell-A1').textContent, '1,234.5');
    page.grid.focus();
    const pending = page.clipboard('copy');
    page.select('C1');
    page.clipboard('paste', pending);
    assert.equal(element('cell-C1').textContent, '1,234.5');
    assert.equal(element('group-digits').getAttribute('aria-pressed'), 'true');
    element('group-digits').click();
    assert.equal(element('cell-C1').textContent, '1234.5');
    element('undo').click();
    element('save').click();
    await setImmediate();
    const grouped = { numberFormat: 'number', decimals: 1, grouped: true };
    assert.deepEqual(page.requests[0].changes.map(change => change.format), [source, grouped, grouped]);
});
