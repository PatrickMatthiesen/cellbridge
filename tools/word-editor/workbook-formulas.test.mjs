import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'workbook-client.js', 'workbook-summary.js', 'workbook-charts.js',
    'workbook-formulas.js', 'editor-session.js', 'workbook.js'
].map(name => readFile(new URL(name, assets), 'utf8')));
const workbookId = '19e24826-d120-4747-9e4b-c67676760c17';

async function open(t, { cells = [], date1904 = false, layout, otherSheets = [], write } = {}) {
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', workbookId)
        .replaceAll('{{apiUrl}}', '/api/workbooks/' + workbookId), {
        url: 'https://cellbridge.test/workbooks/' + workbookId, runScripts: 'outside-only', pretendToBeVisual: true
    });
    t.after(() => window.close());
    const { document } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    const editor = element('cell-editor');
    const bar = element('value');
    const popup = element('formula-help');
    const rect = (left, top, width, height) => ({ left, top, right: left + width, bottom: top + height });
    grid.getBoundingClientRect = () => rect(0, 100, 740, 300);
    bar.getBoundingClientRect = () => rect(175, 65, 490, 30);
    editor.getBoundingClientRect = () => rect(parseFloat(editor.style.left) - grid.scrollLeft,
        100 + parseFloat(editor.style.top) - grid.scrollTop,
        parseFloat(editor.style.width), parseFloat(editor.style.height));
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    grid.scrollTo = (left, top) => { grid.scrollLeft = left; grid.scrollTop = top; };
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} };
    const sheet = { name: "Jan's totals", readOnly: false, readOnlyRanges: [], date1904, cells, layout };
    const view = {
        name: 'Workbook', version: 'v1', csrfToken: 'token', canWrite: true, canEdit: true, sheets: [sheet, ...otherSheets]
    };
    const requests = [];
    window.fetch = async (_, { method, body }) => {
        const request = body && JSON.parse(body);
        requests.push({ method, request });
        return method === 'POST' && write ? write(request, view) : Response.json(view);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('save-status').textContent, 'Saved');
    return {
        window, document, element, grid, editor, bar, popup, requests,
        options: () => [...popup.querySelectorAll('[role=option]')].map(option => option.textContent),
        outlines: () => [...element('formula-references').children],
        hint: () => popup.querySelector('[role=status]').textContent,
        key: (target, key, options) => target.dispatchEvent(new window.KeyboardEvent('keydown', {
            key, bubbles: true, cancelable: true, ...options
        })),
        type(input, value, caret = value.length, inputType = 'insertText') {
            input.dispatchEvent(new window.InputEvent('beforeinput', { bubbles: true, inputType }));
            input.value = value;
            input.setSelectionRange(caret, caret);
            input.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType }));
        },
        mouse(type, target, buttons = 0) {
            return target.dispatchEvent(new window.MouseEvent(type, { bubbles: true, cancelable: true, buttons, detail: 1 }));
        },
        async scroll(top) {
            grid.scrollTop = top;
            grid.dispatchEvent(new window.Event('scroll'));
            await new Promise(resolve => window.requestAnimationFrame(resolve));
        }
    };
}

test('function suggestions support keyboard navigation and preserve the draft and caret', async t => {
    const page = await open(t);
    const { bar, grid, document, popup, key, type, element } = page;
    bar.focus();
    type(bar, '=sum');
    assert.deepEqual(page.options().map(option => option.split('(')[0]), ['SUM', 'SUMIF', 'SUMIFS', 'SUMPRODUCT']);
    assert.equal(popup.hidden, false);
    assert.match(popup.querySelector('.formula-description').textContent, /Adds numbers/);
    key(bar, 'ArrowDown');
    assert.match(popup.querySelector('.formula-description').textContent, /condition/);
    assert.equal(element(bar.getAttribute('aria-activedescendant')).textContent, 'SUMIF(range, criteria, [sum_range])');
    key(bar, 'Tab');
    assert.equal(document.activeElement, bar);
    assert.equal(bar.value, '=SUMIF(');
    assert.equal(bar.selectionStart, 7);
    assert.match(page.hint(), /^SUMIF\(/);
    type(bar, '=SUMIF(B2:B4,">2")');
    assert.equal(key(bar, 'Enter'), false);
    assert.equal(document.activeElement, grid);
    assert.equal(element('address').value, 'A2');
    assert.equal(popup.hidden, true);
    assert.equal(page.outlines().length, 0);
});

test('autocomplete covers the browser formula parser catalog', async t => {
    const parser = await readFile(new URL('../BrowserFormula.cs', assets), 'utf8');
    const mapping = parser.slice(parser.indexOf('var function = name switch'), parser.indexOf('var arguments = new List<Expression>'));
    const supported = [...mapping.matchAll(/"([A-Z][A-Z0-9]*)"/g)].map(([, name]) => name).sort();
    const page = await open(t);
    const suggested = [];
    page.bar.focus();
    for (const letter of 'ABCDEFGHIJKLMNOPQRSTUVWXYZ') {
        page.type(page.bar, '=' + letter);
        suggested.push(...page.options().map(option => option.split('(')[0]));
    }
    assert.ok(supported.length > 30);
    assert.deepEqual(suggested, supported);
    page.key(page.bar, 'Escape');
    page.key(page.bar, 'Escape');
    page.element('formula-functions').click();
    const list = page.element('function-list');
    assert.deepEqual([...list.options].map(item => item.value), supported);
    for (const name of supported) {
        list.value = name;
        list.dispatchEvent(new page.window.Event('change'));
        assert.ok(page.element('function-signature').textContent.startsWith(name + '('));
        assert.ok(page.element('function-example').textContent.startsWith('=' + name + '('));
        assert.ok(page.element('function-description').textContent.length > 10);
    }
});

test('LOG10 completes as a function without taking over a typed cell address', async t => {
    const page = await open(t);
    const { bar, type, key } = page;
    bar.focus();
    type(bar, '=log');
    assert.deepEqual(page.options(), ['LOG(number, [base])', 'LOG10(number)']);
    key(bar, 'ArrowDown');
    key(bar, 'Tab');
    assert.equal(bar.value, '=LOG10(');
    type(bar, '=LOG10(C2');
    assert.equal(page.hint(), 'LOG10(number)');
    assert.equal(page.outlines().length, 1);
    type(bar, '=LOG10');
    assert.deepEqual(page.options(), []);
});

test('TEXTJOIN autocomplete and prefixed calls show the same signature', async t => {
    const page = await open(t);
    const signature = 'TEXTJOIN(delimiter, ignore_empty, text1, [text2], …)';
    page.bar.focus();
    page.type(page.bar, '=textj');
    assert.deepEqual(page.options(), [signature]);
    page.key(page.bar, 'Tab');
    assert.equal(page.bar.value, '=TEXTJOIN(');
    assert.equal(page.hint(), signature);
    page.type(page.bar, '=IF(TRUE,_xlfn.TEXTJOIN(",",TRUE,');
    assert.equal(page.hint(), signature);
    page.type(page.bar, '=IF(TRUE,"_xlfn.TEXTJOIN(",');
    assert.match(page.hint(), /^IF\(/);
});

test('clicking a suggestion replaces only the function token and preserves an existing opening parenthesis', async t => {
    const page = await open(t);
    const { bar, document, popup, window, type, key } = page;
    bar.focus();
    type(bar, '=IF(A1, rou (B2, 1), C3)', 11);
    assert.deepEqual(page.options().map(option => option.split('(')[0]), ['ROUND', 'ROUNDDOWN', 'ROUNDUP']);
    const choice = popup.querySelectorAll('[role=option]')[2];
    assert.equal(choice.dispatchEvent(new window.Event('pointerdown', { bubbles: true, cancelable: true })), false);
    choice.click();
    assert.equal(document.activeElement, bar);
    assert.equal(bar.value, '=IF(A1, ROUNDUP (B2, 1), C3)');
    assert.equal(bar.value.slice(0, bar.selectionStart), '=IF(A1, ROUNDUP (');
    assert.equal(page.hint(), 'ROUNDUP(number, num_digits)');
    type(bar, '=SUM(SU');
    key(bar, 'Escape');
    assert.equal(bar.value, '=SUM(SU');
    assert.equal(popup.hidden, true);
    bar.dispatchEvent(new window.Event('selectionchange'));
    assert.equal(popup.hidden, true);
    key(bar, 'Escape');
    assert.equal(bar.value, '');
    assert.equal(document.activeElement, page.grid);
});

test('true formulas outline local cell and range references in both editors', async t => {
    const formula = `=SUM($B$4:A2,'Jan''s totals'!$D3,Other!E2:F3,Table1[[#Data],[G4]],[@H5],"I6 ""J7""",K8,K$8,1E3,LOG10(2),[External]Other!A4)`;
    const page = await open(t, { cells: [
        { address: 'A1', rawType: 'formula', value: '12', formula, calculated: true, resultType: 'number', readOnly: false }
    ] });
    const { bar, editor, grid, element, key } = page;
    function checkOutlines() {
        const [range, qualified, repeated] = page.outlines();
        assert.equal(page.outlines().length, 3);
        assert.equal(range.style.left, element('cell-A2').style.left);
        assert.equal(range.style.top, element('cell-A2').parentElement.style.top);
        assert.equal(range.style.width, '252px');
        assert.equal(range.style.height, '84px');
        assert.equal(qualified.style.left, element('cell-D3').style.left);
        assert.equal(repeated.style.left, 46 + 10 * 126 + 'px');
        assert.deepEqual(page.outlines().map(outline => outline.dataset.color), ['0', '1', '2']);
    }
    bar.focus();
    checkOutlines();
    bar.blur();
    assert.equal(page.outlines().length, 0);
    grid.focus();
    key(grid, 'F2');
    assert.equal(editor.value, formula);
    checkOutlines();
    assert.equal(element('address').value, 'A1');
    key(editor, 'Escape');
    assert.equal(editor.hidden, true);
    assert.equal(page.outlines().length, 0);
});

test('a frozen editor and its formula references track both axes across multiple scrolls', async t => {
    const page = await open(t, { layout: { frozenRows: 1, frozenColumns: 1 } });
    const { grid, key, editor, type, element } = page;
    grid.focus();
    key(grid, '=');
    type(editor, '=SUM(A1:C3,B2,A80,F1)');
    const [range, covered, column, row] = page.outlines();
    grid.scrollLeft = 64;
    await page.scroll(20);
    assert.equal(range.style.width, '128px');
    assert.equal(range.style.height, '40px');
    grid.scrollLeft = 256;
    await page.scroll(1500);
    assert.equal(page.outlines()[0], range);
    for (const { style } of [editor, range, element('selection')]) {
        assert.equal(style.left, '302px');
        assert.equal(style.top, '1528px');
        assert.equal(style.width, '64px');
        assert.equal(style.height, '20px');
    }
    assert.ok(covered.style.clipPath);
    assert.equal(column.style.left, editor.style.left);
    assert.equal(row.style.top, editor.style.top);
    assert.equal(element('cell-B2'), null);
    type(editor, '=');
    page.mouse('mousedown', element('cell-A80'), 1);
    assert.equal(editor.value, '=A80');
});

test('scrolling clips the in-cell popup and preserves outlines without rendering referenced rows', async t => {
    const page = await open(t);
    const { grid, editor, popup, element, document, type, key } = page;
    grid.focus();
    key(grid, '=');
    type(editor, '=A80+SU');
    assert.equal(popup.hidden, false);
    assert.equal(element('cell-A80'), null);
    const [outline] = page.outlines();
    assert.equal(outline.style.top, 80 * 28 + 'px');
    await page.scroll(79 * 28);
    assert.equal(popup.hidden, true);
    assert.equal(editor.hasAttribute('aria-activedescendant'), false);
    assert.equal(element('cell-A80').parentElement.style.top, outline.style.top);
    assert.equal(page.outlines()[0], outline);
    assert.equal(document.activeElement, editor);
    await page.scroll(0);
    assert.equal(popup.hidden, false);
    assert.ok(editor.hasAttribute('aria-activedescendant'));
    key(editor, 'Escape');
    key(editor, 'Escape');
    element('zoom-in').click();
    grid.focus();
    key(grid, '=');
    type(editor, '=A80');
    assert.equal(page.outlines()[0].style.top, 80 * 31 + 'px');
});

test('paste, literal equals text, IME composition and cell validation keep their existing behavior', async t => {
    const range = { startRow: 2, startColumn: 1, endRow: 2, endColumn: 1 };
    const page = await open(t, {
        cells: [
            { address: 'A1', rawType: 'string', value: '=SUM(A3)', formula: null, readOnly: false },
            { address: 'A2', rawType: 'number', value: '1', formula: null, readOnly: false }
        ],
        layout: {
            validations: [{ ranges: [range], minimum: 0, maximum: 3, allowBlank: false }]
        }
    });
    const { bar, grid, window, element, type, key } = page;
    bar.focus();
    assert.equal(bar.value, '=SUM(A3)');
    assert.equal(page.outlines().length, 0);
    key(bar, 'Enter');
    assert.equal(element('address').value, 'A2');
    bar.focus();
    type(bar, '=SU');
    assert.equal(page.popup.hidden, true);
    key(bar, 'Enter');
    assert.match(element('notice-text').textContent, /whole number between 0 and 3/);
    assert.equal(window.document.activeElement, bar);
    key(bar, 'Escape');
    assert.equal(window.document.activeElement, grid);

    const editable = await open(t);
    editable.bar.focus();
    editable.type(editable.bar, '=SUM(A2)', 8, 'insertFromPaste');
    assert.equal(editable.outlines().length, 0);
    assert.equal(editable.popup.hidden, true);
    assert.equal(editable.element('cell-state').textContent, '');
    editable.type(editable.bar, '=SU');
    // Editing past the original leading equals preserves the pasted text type.
    assert.equal(editable.popup.hidden, true);
    editable.type(editable.bar, '');
    editable.type(editable.bar, '=SU');
    assert.equal(editable.popup.hidden, false);
    editable.bar.dispatchEvent(new editable.window.CompositionEvent('compositionstart'));
    assert.equal(editable.popup.hidden, true);
    assert.equal(editable.key(editable.bar, 'Enter'), true);
    assert.equal(editable.document.activeElement, editable.bar);
    editable.bar.dispatchEvent(new editable.window.CompositionEvent('compositionend'));
    assert.equal(editable.popup.hidden, false);
});

test('picking a range replaces only the operand at the caret and keeps the formula editor focused', async t => {
    const page = await open(t);
    const { bar, document, element, key, mouse, type, grid } = page;
    bar.focus();
    type(bar, '=SUM(,D2)', 5);
    mouse('mousedown', element('cell-C4'), 1);
    assert.equal(bar.value, '=SUM(C4,D2)');
    mouse('mousemove', element('cell-B2'), 1);
    mouse('mouseup', document);
    mouse('click', element('cell-B2'));
    assert.equal(bar.value, '=SUM(B2:C4,D2)');
    assert.equal(bar.selectionStart, 10);
    assert.equal(document.activeElement, bar);
    assert.equal(element('address').value, 'A1');
    assert.equal(page.outlines().length, 2);
    element('cell-D4').click();
    assert.equal(bar.value, '=SUM(D4,D2)');
    assert.equal(element('save-status').textContent, 'Unsaved changes');

    type(bar, '=SUM(D4,D2)');
    mouse('mousedown', element('cell-B3'), 1);
    mouse('mouseup', document);
    assert.equal(element('address').value, 'B3');
    assert.equal(document.activeElement, grid);
    assert.equal(page.outlines().length, 0);
    assert.equal(element('undo').disabled, false);
    key(grid, 'z', { ctrlKey: true });
    assert.equal(element('save-status').textContent, 'Saved');
});

test('picking inserts at a range endpoint or replaces a fully selected value operand', async t => {
    const page = await open(t);
    const { bar, document, editor, element, grid, key, mouse, type } = page;
    key(grid, '=');
    mouse('mousedown', element('cell-B2'), 1);
    mouse('mouseup', document);
    mouse('click', element('cell-B2'));
    assert.equal(editor.value, '=B2');
    assert.equal(document.activeElement, editor);
    key(editor, 'Escape');

    bar.focus();
    type(bar, '=SUM(C2:)', 8);
    element('cell-C4').click();
    assert.equal(bar.value, '=SUM(C2:C4)');
    assert.equal(bar.selectionStart, 10);
    type(bar, '=SUM(42,C3)');
    bar.setSelectionRange(5, 7);
    element('cell-B2').click();
    assert.equal(bar.value, '=SUM(B2,C3)');
    key(bar, 'Escape');

    for (const [draft, start, end] of [['=SUM(42,C3)', 6, 7], ['=SUM("42",C3)', 6, 8]]) {
        bar.focus();
        type(bar, draft);
        bar.setSelectionRange(start, end);
        mouse('mousedown', element('cell-B3'), 1);
        mouse('mouseup', document);
        assert.equal(document.activeElement, grid);
        key(grid, 'z', { ctrlKey: true });
    }
});

test('picking across sheets preserves the source and focus during a pending save and saves the quoted reference there', async t => {
    const delayed = Promise.withResolvers();
    const page = await open(t, {
        otherSheets: [{ name: "Team's forecast", readOnly: true, readOnlyRanges: [], cells: [] }],
        async write(request, view) {
            if (request.version === 'v1') return delayed.promise;
            return Response.json({ ...view, version: 'v3' });
        }
    });
    const { bar, document, editor, element, grid, key, requests, type } = page;
    const firstSheet = "Jan's totals";
    bar.focus();
    type(bar, '7');
    key(bar, 'Enter');
    element('save').click();
    await setImmediate();
    assert.equal(requests[1].request.changes[0].address, 'A1');
    key(grid, '=');
    type(editor, '=SUM(B3,');
    const picker = element('sheet-picker');
    picker.focus();
    picker.value = "Team's forecast";
    picker.dispatchEvent(new page.window.Event('change', { bubbles: true }));
    assert.equal(grid.getAttribute('aria-label'), "Worksheet Team's forecast");
    assert.equal(editor.hidden, true);
    assert.equal(bar.readOnly, false);
    assert.equal(bar.value, '=SUM(B3,');
    assert.equal(document.activeElement, bar);
    assert.equal(page.outlines().length, 0);
    element('cell-C2').click();
    assert.equal(bar.value, "=SUM(B3,'Team''s forecast'!C2");
    assert.equal(page.outlines().length, 1);

    delayed.resolve(Response.json({
        name: 'Workbook', version: 'v2', csrfToken: 'token', canWrite: true, canEdit: true,
        sheets: [
            { name: firstSheet, readOnly: false, readOnlyRanges: [],
                cells: [{ address: 'A1', value: '7', rawType: 'number', formula: null, readOnly: false }] },
            { name: "Team's forecast", readOnly: true, readOnlyRanges: [], cells: [] }
        ]
    }));
    await setImmediate();
    assert.equal(grid.getAttribute('aria-label'), "Worksheet Team's forecast");
    assert.equal(document.activeElement, bar);
    type(bar, bar.value + ')');
    key(bar, 'Enter');
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet ' + firstSheet);
    assert.equal(element('address').value, 'A3');
    assert.equal(document.activeElement, grid);
    element('save').click();
    await setImmediate();
    assert.deepEqual(requests[2].request.changes, [
        { sheet: firstSheet, address: 'A2', value: "=SUM(B3,'Team''s forecast'!C2)", formula: true }
    ]);
});

test('cancel restores the source selection and F4 only cycles cell references in either editor', async t => {
    const target = { name: "Team's forecast", readOnly: false, readOnlyRanges: [], cells: [] };
    const page = await open(t, { otherSheets: [target] });
    const { bar, editor, grid, element, document, key, type } = page;
    bar.focus();
    const formula = '=SUM(\'Team\'\'s forecast\'!C2:D3,"C4",Table1[D5])+LOG10(A2)';
    type(bar, formula, formula.indexOf('C2') + 1);
    for (const range of ['$C$2:$D$3', 'C$2:D$3', '$C2:$D3', 'C2:D3']) {
        assert.equal(key(bar, 'F4'), false);
        assert.equal(bar.value, formula.replace('C2:D3', range));
    }
    for (const token of ['C4', 'D5', 'LOG10']) {
        const inside = bar.value.indexOf(token) + 1;
        bar.setSelectionRange(inside, inside);
        assert.equal(key(bar, 'F4'), true);
        assert.equal(bar.value, formula);
    }
    key(bar, 'Escape');
    key(grid, 'ArrowDown');
    key(grid, '=');
    type(editor, '=B3+');
    editor.setSelectionRange(2, 2);
    assert.equal(key(editor, 'F4'), false);
    assert.equal(editor.value, '=$B$3+');
    editor.setSelectionRange(editor.value.length, editor.value.length);
    element('sheets').children[1].click();
    element('cell-B2').click();
    assert.equal(bar.value, "=$B$3+'Team''s forecast'!B2");
    key(bar, 'Escape');
    assert.equal(element('address').value, 'A2');
    assert.equal(grid.getAttribute('aria-label'), "Worksheet Jan's totals");
    assert.equal(document.activeElement, grid);
    assert.equal(element('save-status').textContent, 'Saved');
});

test('the mobile sheet picker and a touch range keep a formula draft open', async t => {
    const target = { name: 'Forecast', readOnly: false, readOnlyRanges: [], cells: [] };
    const page = await open(t, { otherSheets: [target] });
    const { bar, document, element, grid, key, window } = page;
    function touch(type, target) {
        target.dispatchEvent(new window.PointerEvent(type, {
            pointerType: 'touch', pointerId: 7, isPrimary: true, bubbles: true, cancelable: true,
        }));
    }
    bar.focus();
    page.type(bar, '=SUM(');
    const picker = element('sheet-picker');
    touch('pointerdown', picker);
    bar.blur();
    picker.value = 'Forecast';
    picker.dispatchEvent(new window.Event('change', { bubbles: true }));
    assert.equal(document.activeElement, bar);
    assert.equal(bar.value, '=SUM(');
    touch('pointerdown', element('cell-C4'));
    touch('pointermove', element('cell-B2'));
    touch('pointerup', element('cell-B2'));
    assert.equal(bar.value, "=SUM('Forecast'!B2:C4");
    assert.equal(document.activeElement, bar);
    key(bar, 'Escape');
    assert.equal(grid.getAttribute('aria-label'), "Worksheet Jan's totals");
});

test('fx explains a completed MONTH formula without starting an edit or changing the workbook', async t => {
    const formula = '=MONTH(2)';
    const page = await open(t, { cells: [
        { address: 'C19', rawType: 'formula', value: '1', formula, calculated: true, resultType: 'number', readOnly: false }
    ] });
    const { grid, bar, element, key, document, popup, requests } = page;
    const address = element('address');
    address.focus();
    address.value = 'C19';
    key(address, 'Enter');
    const button = element('formula-functions');
    const panel = element(button.getAttribute('aria-controls'));
    assert.equal(bar.value, formula);
    assert.ok(panel.hidden && popup.hidden);
    assert.equal(document.activeElement, grid);
    assert.equal(page.mouse('pointerdown', button, 1), false);
    button.click();
    assert.equal(document.activeElement, grid);
    assert.equal(button.getAttribute('aria-expanded'), 'true');
    assert.equal(panel.hidden, false);
    assert.equal(element('function-signature').textContent, 'MONTH(serial_number)');
    assert.match(element('function-description').textContent, /serial numbers/);
    assert.match(element('function-note').textContent, /serial 2 is January 2, 1900. January is month 1/);
    assert.equal(element('function-example').textContent, '=MONTH(DATE(2026,2,14))');
    assert.match(element('function-example-result').textContent, /2 for February/);
    assert.equal(key(grid, 'Escape'), false);
    assert.equal(button.getAttribute('aria-expanded'), 'false');
    assert.ok(panel.hidden);
    assert.equal(address.value, 'C19');
    assert.equal(bar.value, formula);
    assert.equal(element('save-status').textContent, 'Saved');
    assert.ok(element('undo').disabled);
    assert.equal(requests.length, 1);
});

test('MONTH help respects the date system and limits date explanations to direct literals', async t => {
    for (const date1904 of [false, true]) {
        const { bar, element, type, key, document, grid } = await open(t, { date1904 });
        bar.focus();
        for (const [expression, expected] of [
            ['0', date1904 ? /January 1, 1904/ : /day 0 of January 1900/],
            ['2', date1904 ? /January 3, 1904/ : /January 2, 1900/],
            ['60', date1904 ? /March 1, 1904/ : /February 29, 1900.*fictitious/],
            ['61', date1904 ? /March 2, 1904/ : /March 1, 1900/],
            ['A2', /^$/], ['2+1', /^$/], ['DATE(2026,2,14)', /^$/], ['"2"', /^$/]
        ]) {
            type(bar, '=month( ' + expression + ' )');
            element('formula-functions').click();
            assert.match(element('function-note').textContent, expected);
            key(bar, 'Escape');
            assert.equal(document.activeElement, bar);
            assert.equal(element('function-panel').hidden, true);
            assert.ok(grid.hasAttribute('data-editing-cell'));
        }
    }
});

test('keyboard help follows nested calls and restores the in-cell caret for range picking', async t => {
    const { element, key, grid, editor, document, type, mouse, popup } = await open(t);
    const panel = element('function-panel');
    grid.focus();
    key(grid, '=');
    type(editor, '=IF(TRUE,MONTH(),0)', 15);
    assert.equal(key(editor, 'F3', { shiftKey: true }), false);
    assert.equal(document.activeElement, panel);
    assert.equal(popup.hidden, true);
    assert.equal(element('function-signature').textContent, 'MONTH(serial_number)');
    element('function-browse').click();
    const search = element('function-search');
    assert.equal(document.activeElement, search);
    type(search, 'day');
    assert.equal(element('function-list').value, 'DAY');
    key(search, 'Escape');
    assert.equal(document.activeElement, editor);
    assert.equal(editor.selectionStart, 15);
    assert.equal(editor.value, '=IF(TRUE,MONTH(),0)');
    assert.ok(grid.hasAttribute('data-editing-cell'));
    element('formula-functions').click();
    const cell = element('cell-C4');
    mouse('pointerdown', cell, 1);
    mouse('mousedown', cell, 1);
    mouse('mouseup', document);
    assert.ok(panel.hidden);
    assert.equal(editor.value, '=IF(TRUE,MONTH(C4),0)');
    assert.equal(document.activeElement, editor);
    key(editor, 'Escape');
    assert.equal(element('save-status').textContent, 'Saved');
});

test('browse, search and insert functions without committing blank, literal or nested drafts', async t => {
    const { bar, element, key, type, document, grid } = await open(t);
    const button = element('formula-functions');
    const search = element('function-search');
    const insert = element('function-insert');
    button.focus();
    button.click();
    assert.equal(document.activeElement, search);
    type(search, 'nothing matches');
    assert.ok(element('function-list').hidden && insert.hidden);
    type(search, 'month');
    assert.equal(element('function-list').value, 'MONTH');
    assert.equal(insert.hidden, false);
    insert.click();
    assert.equal(document.activeElement, bar);
    assert.equal(bar.value, '=MONTH(');
    assert.equal(bar.selectionStart, 7);
    key(bar, 'Escape');
    assert.equal(document.activeElement, grid);

    bar.focus();
    type(bar, '=a "quote"', 3, 'insertFromPaste');
    button.click();
    assert.equal(element('function-catalog').hidden, false);
    search.focus();
    type(search, 'trim');
    insert.click();
    assert.equal(bar.value, '=TRIM("=a ""quote""")');
    assert.equal(element('cell-state').textContent, 'Formula');
    assert.equal(document.activeElement, bar);
    assert.ok(grid.hasAttribute('data-editing-cell'));
    type(bar, '=IF(TRUE,,0)', 9);
    button.click();
    element('function-browse').click();
    type(search, 'sum');
    insert.click();
    assert.equal(bar.value, '=IF(TRUE,SUM(),0)');
    assert.equal(bar.selectionStart, 13);
    assert.equal(document.activeElement, bar);
    assert.ok(grid.hasAttribute('data-editing-cell'));
    key(bar, 'Escape');
    assert.equal(element('save-status').textContent, 'Saved');
});

test('read-only formulas have help but no insertion, and literal equals text opens the catalog', async t => {
    const { element, grid, key } = await open(t, { cells: [
        { address: 'A1', rawType: 'formula', value: 'a', formula: '=_xlfn.TEXTJOIN(",",TRUE,B2:B4)', calculated: true, resultType: 'string', readOnly: true },
        { address: 'A2', rawType: 'string', value: '=MONTH(2)', formula: null, readOnly: false }
    ] });
    const button = element('formula-functions');
    grid.focus();
    button.click();
    assert.match(element('function-signature').textContent, /^TEXTJOIN\(/);
    element('function-browse').click();
    assert.ok(element('function-insert').hidden);
    element('function-close').click();
    key(grid, 'ArrowDown');
    button.click();
    assert.equal(element('function-catalog').hidden, false);
    assert.equal(element('function-insert').hidden, false);
});

test('function help stays inside a narrow visible viewport and leaves the expansion control alone', async t => {
    const { element, window } = await open(t);
    const button = element('formula-functions');
    const panel = element('function-panel');
    const viewport = Object.assign(new window.EventTarget(), { offsetTop: 0, offsetLeft: 0, width: 320, height: 480 });
    Object.defineProperty(window, 'visualViewport', { value: viewport });
    button.getBoundingClientRect = () => ({ top: 100, bottom: 130, left: 164 });
    Object.defineProperties(panel, { offsetWidth: { value: 304 }, offsetHeight: { value: 240 } });
    button.click();
    assert.equal(element('expand-formula').getAttribute('aria-expanded'), 'false');
    assert.equal(panel.style.left, '8px');
    assert.equal(panel.style.top, '134px');
    assert.equal(panel.style.maxWidth, '304px');
    viewport.offsetTop = 160;
    viewport.height = 260;
    window.dispatchEvent(new window.Event('resize'));
    assert.equal(panel.style.top, '168px');
    assert.equal(panel.style.maxHeight, '244px');
});
