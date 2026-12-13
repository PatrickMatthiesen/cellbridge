import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const readAsset = name => readFile(new URL(name, assets), 'utf8');
const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'workbook-client.js', 'workbook-summary.js', 'editor-session.js', 'workbook.js',
].map(readAsset));
const id = '19e24826-d120-4747-9e4b-c67676760c17';

function cell(address, value, options = {}) {
    return { address, value, formula: null, rawType: 'string', readOnly: false, calculated: false, ...options };
}

function sheet(name, cells, options = {}) {
    return { name, cells, readOnly: false, readOnlyRanges: [], date1904: false, ...options };
}

function view(number, sheets, options = {}) {
    return { name: 'Test workbook', version: 'v' + number, csrfToken: 'token-' + number,
        canWrite: true, canEdit: true, mergeScope: 'generation-and-sheets', sheets, ...options };
}

const conflict = () => Response.json({ error: 'The workbook changed.' }, { status: 409 });
const offline = () => { throw new Error('Connection lost'); };
const unsupportedFill = { fill: 'unsupported', fillId: 3, fillFingerprint: 'a'.repeat(64) };
const base = view(1, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'before')])]);
const fresh = view(2, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'peer')])]);
const saved = view(3, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'peer')])]);

function openWorkbook(t, initial, ...responses) {
    return openWorkbookWithResponder(t, initial, (_, index) => responses[index - 1]);
}

async function openWorkbookWithResponder(t, initial, respond) {
    t.mock.timers.enable({ apis: ['setTimeout', 'setInterval'] });
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id)
        .replaceAll('{{apiUrl}}', '/api/workbooks/' + id), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
    const { document } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    grid.style.cssText = '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    const requests = [];
    const presenceRequests = [];
    const readSignals = [];
    let peerVersion = initial.version;
    let online = true;
    Object.defineProperty(window.navigator, 'onLine', { get: () => online });
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} };
    Object.assign(window, { setTimeout, clearTimeout, setInterval, clearInterval });
    window.fetch = async (url, { method, headers, body, signal }) => {
        const path = new URL(url, window.location.href).pathname;
        const token = new Headers(headers).get('X-CellBridge-CSRF');
        if (path.endsWith('/presence')) {
            presenceRequests.push({ path, method, token });
            return Response.json({ version: peerVersion, canWrite: true, collaborators: [{ name: 'Peer' }] });
        }
        const index = requests.length;
        const request = { method, token, body: body && JSON.parse(body) };
        requests.push(request);
        if (method === 'GET') readSignals.push(signal);
        const response = index === 0 ? initial : respond(request, index);
        return typeof response === 'function' ? response() : Response.json(response);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('save-status').textContent, 'Saved');

    const value = element('value');
    return {
        element, requests, presenceRequests, readSignals, value,
        async advance(ms) {
            t.mock.timers.tick(ms);
            await setImmediate();
        },
        reportPeerVersion(version) { peerVersion = version; },
        connection(connected) {
            online = connected;
            window.dispatchEvent(new window.Event(online ? 'online' : 'offline'));
        },
        methods: () => requests.map(request => request.method),
        status: () => element('save-status').textContent,
        notice: () => element('notice-text').textContent,
        save: () => document.dispatchEvent(new window.KeyboardEvent('keydown', { key: 's', ctrlKey: true })),
        autoSave() {
            Object.defineProperty(document, 'visibilityState', { value: 'hidden', configurable: true });
            document.dispatchEvent(new window.Event('visibilitychange'));
        },
        select(address) {
            const name = element('address');
            name.focus();
            name.value = address;
            name.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Enter' }));
        },
        switchSheet(name) {
            [...element('sheets').children].find(button => button.textContent === name).click();
        },
        shortcut(key, modifiers = { ctrlKey: true }) {
            const event = new window.KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers });
            grid.dispatchEvent(event);
            return event.defaultPrevented;
        },
        choose(id, value) {
            const control = element(id);
            assert.equal(control.disabled, false);
            control.value = value;
            control.dispatchEvent(new window.Event('change', { bubbles: true }));
        },
        edit(address, text, { draft = false } = {}) {
            this.select(address);
            value.focus();
            value.value = text;
            value.dispatchEvent(new window.InputEvent('input', { bubbles: true, inputType: 'insertText' }));
            if (!draft) value.blur();
        },
    };
}

test('a disjoint conflict retries one atomic multi-sheet batch and renders fresh server cells', async t => {
    const original = view(1, [
        sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'before')]),
        sheet('Sheet2', [cell('B1', '2', { rawType: 'formula', formula: '=C1', calculated: true })]),
    ]);
    const latest = view(2, [
        sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'peer')]),
        sheet('Sheet2', [cell('B1', '3', { rawType: 'formula', formula: '=C1', calculated: true }), cell('C1', '3')]),
    ]);
    const merged = view(3, [
        sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'peer'), cell('C1', 'new')]),
        sheet('Sheet2', [cell('B1', '4', { rawType: 'formula', formula: '=C1+1', calculated: true }), cell('C1', '3')]),
    ]);
    const editor = await openWorkbook(t, original, conflict, latest, merged);
    editor.edit('A1', 'local');
    editor.edit('C1', 'new');
    editor.switchSheet('Sheet2');
    editor.edit('B1', '=C1+1');
    editor.save();
    await setImmediate();

    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET', 'POST']);
    const changes = [
        { sheet: 'Sheet1', address: 'A1', value: 'local' },
        { sheet: 'Sheet1', address: 'C1', value: 'new' },
        { sheet: 'Sheet2', address: 'B1', value: '=C1+1', formula: true },
    ];
    assert.deepEqual(editor.requests[1], { method: 'POST', token: 'token-1', body: { version: 'v1', changes } });
    assert.deepEqual(editor.requests[3], { method: 'POST', token: 'token-2', body: { version: 'v2', changes } });
    assert.equal(editor.status(), 'Saved');
    assert.equal(editor.value.value, '=C1+1');
    assert.equal(editor.element('cell-B1').textContent, '4');
    editor.switchSheet('Sheet1');
    assert.equal(editor.element('cell-B1').textContent, 'peer');
    assert.equal(editor.element('cell-C1').textContent, 'new');
});

const target = options => view(2, [sheet('Sheet1', [cell('A1', 'original', options)])]);
const range = { startRow: 1, startColumn: 1, endRow: 1, endColumn: 1 };
const formulaCell = formula => cell('A1', '1', { formula, rawType: 'formula', calculated: true });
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
    assert.equal(pressed('no-fill'), 'mixed');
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
    assert.equal(pressed('no-fill'), 'true');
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

test('undo restores the exact imported date format ID and redo recognizes the acknowledged percent preset', async t => {
    const date = { numberFormat: 'date', numberFormatId: 14 };
    const percent = { numberFormat: 'percent', numberFormatId: 10 };
    const formatted = (version, format) => view(version, [sheet('Sheet1', [
        cell('A1', '45292', { rawType: 'number', format }),
    ])]);
    const editor = await openWorkbook(t, formatted(1, date), formatted(2, percent), formatted(3, date));
    const patch = { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true };

    editor.choose('number-format', 'percent');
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
    const formatted = (version, format) => view(version, [sheet('Sheet1', [cell('A1', 'value', { format })])]);
    const editor = await openWorkbook(t, formatted(1, unsupportedFill), formatted(2, {}),
        formatted(3, unsupportedFill), formatted(4, solid));
    const patch = { sheet: 'Sheet1', address: 'A1', value: '', formatOnly: true };
    const noFill = editor.element('no-fill');
    assert.equal(noFill.getAttribute('aria-pressed'), 'false');
    assert.match(editor.element('fill-color').getAttribute('aria-label'), /Unsupported fill/);
    assert.equal(editor.element('cell-A1').classList.contains('has-fill'), false);

    noFill.click();
    assert.equal(noFill.getAttribute('aria-pressed'), 'true');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ ...patch, format: { fill: 'none' } }]);

    editor.element('undo').click();
    assert.equal(noFill.getAttribute('aria-pressed'), 'false');
    editor.element('redo').click();
    assert.equal(noFill.getAttribute('aria-pressed'), 'true');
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
    const formatted = (version, format) => view(version, [sheet('Sheet1', [cell('A1', 'value', { format })])]);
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
    assert.equal(editor.value.ownerDocument.activeElement, editor.value);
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
    assert.equal(editor.value.ownerDocument.activeElement, editor.value);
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
    assert.equal(grid.ownerDocument.activeElement, grid);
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
    assert.equal(tabs.ownerDocument.activeElement, tabs.firstElementChild);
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

        assert.equal(editor.value.ownerDocument.activeElement, editor.value);
        assert.equal(editor.value.value, draft ?? 'before');
        assert.equal(editor.element('cell-B1').textContent, 'before');
        assert.equal(editor.status(), draft ? 'Unsaved changes' : 'Saved');
        assert.deepEqual(editor.methods(), ['GET', 'GET']);
    });
}
