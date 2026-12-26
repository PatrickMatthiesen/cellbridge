import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { closeAfterTest, readAsset } from './test-assets.mjs';

const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'workbook-client.js', 'editor-session.js', 'workbook.js',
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

const internalLink = (address, targetSheet, targetAddress) => ({ address, targetSheet, targetAddress });

function mouse(element, type, options = {}) {
    const { MouseEvent } = element.ownerDocument.defaultView;
    element.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, detail: 1, ...options }));
}

function openWorkbook(t, initial, ...responses) {
    return openWorkbookWithResponder(t, initial, (_, index) => responses[index - 1]);
}

test('clicking a merged hyperlink or pressing Enter selects and reveals its destination', async t => {
    const original = view(1, [
        sheet('Atlas', [cell('B2', 'Field log', { readOnly: true })], { layout: {
            merges: [{ startRow: 2, startColumn: 2, endRow: 2, endColumn: 4 }],
            internalLinks: [internalLink('B2', 'Field log', 'DX10000')],
        } }),
        sheet('Field log', [], { readOnly: true, layout: { internalLinks: [internalLink('DX10000', 'Field log', 'C4')] } }),
    ], { canEdit: false, canWrite: false });
    const editor = await openWorkbookWithResponder(t, original, () => undefined, { initialStatus: 'View only' });
    const grid = editor.element('grid');
    const source = editor.element('cell-B2');
    assert.equal(source.getAttribute('aria-readonly'), 'true');
    assert.equal(source.getAttribute('aria-keyshortcuts'), 'Enter');
    assert.equal(source.title, 'Go to Field log!DX10000');
    assert.equal(source.querySelector('[href]'), null);
    mouse(source, 'mousedown');
    mouse(source, 'mouseup');
    mouse(source, 'click');
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Field log');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-DX10000');
    assert.equal(grid.ownerDocument.activeElement, grid);
    assert.ok(grid.scrollLeft > 0 && grid.scrollTop > 0);

    assert.equal(editor.shortcut('Enter', {}), true);
    assert.equal(editor.element('address').value, 'C4');
    assert.deepEqual(editor.methods(), ['GET']);
});

test('link gestures preserve range selection and ignore unavailable destinations', async t => {
    const original = view(1, [
        sheet('Atlas', [cell('A1', 'Link', { readOnly: true })], { layout: { internalLinks: [
            internalLink('A1', 'Field log', 'A1'), internalLink('A2', 'Hidden sheet', 'A1'),
            internalLink('A3', 'Field log', 'A10001'), internalLink('A4', 'Field log', 'A2'),
            internalLink('A5', 'https://untrusted.example', 'A1'),
        ] } }),
        sheet('Field log', [], { layout: { rowHeights: { 2: 0 } } }),
    ]);
    const editor = await openWorkbook(t, original);
    const grid = editor.element('grid');
    const source = editor.element('cell-A1');
    for (const cellAddress of ['A2', 'A3', 'A4', 'A5'])
        assert.equal(editor.element('cell-' + cellAddress).classList.contains('internal-link'), false);

    mouse(source, 'mousedown', { shiftKey: true });
    mouse(source, 'mouseup', { shiftKey: true });
    mouse(source, 'click', { shiftKey: true });
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Atlas');

    mouse(source, 'mousedown');
    mouse(editor.element('cell-B1'), 'mousemove', { buttons: 1 });
    mouse(source, 'mouseup');
    mouse(source, 'click');
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Atlas');
    assert.equal(editor.element('address').value, 'A1:B1');
    editor.shortcut('Enter', {});
    assert.equal(grid.getAttribute('aria-label'), 'Worksheet Atlas');
});

test('link activation keeps an invalid draft open and commits a valid draft before navigation', async t => {
    const original = view(1, [
        sheet('Atlas', [cell('A1', 'Link', { readOnly: true }), cell('B1', '2')], { layout: {
            internalLinks: [internalLink('A1', 'Field log', 'A1')],
            validations: [{ ranges: [{ startRow: 1, startColumn: 2, endRow: 1, endColumn: 2 }],
                minimum: 0, maximum: 3, allowBlank: false }],
        } }),
        sheet('Field log', []),
    ]);
    const editor = await openWorkbook(t, original);
    const clickLink = () => {
        const source = editor.element('cell-A1');
        mouse(source, 'mousedown');
        mouse(source, 'mouseup');
        mouse(source, 'click');
    };
    editor.edit('B1', '9', { draft: true });
    clickLink();
    assert.equal(editor.element('grid').getAttribute('aria-label'), 'Worksheet Atlas');
    assert.equal(editor.value.value, '9');
    assert.match(editor.notice(), /Enter a whole number between 0 and 3/);

    editor.edit('B1', '3', { draft: true });
    clickLink();
    assert.equal(editor.element('grid').getAttribute('aria-label'), 'Worksheet Field log');
    assert.equal(editor.status(), 'Unsaved changes');
    editor.switchSheet('Atlas');
    assert.equal(editor.element('cell-B1').textContent, '3');
});

test('literal-choice dropdowns and bounded decimal inputs preserve numeric display and reject invalid edits', async t => {
    const range = (row, column) => [{ startRow: row, endRow: row, startColumn: column, endColumn: column }];
    const layout = { validations: [
        { ranges: range(2, 2), choices: ['0', '10', '14'], literalList: true, allowBlank: true },
        { ranges: range(8, 4), choices: ['NONE', 'ARTISAN'], literalList: true, allowBlank: false },
        { ranges: range(8, 5), decimal: true, minimum: 0, maximum: 0.99, allowBlank: false },
    ] };
    const cells = (number, profession, decimal) => [
        cell('B2', number, { rawType: 'number', format: { numberFormat: 'number' } }),
        cell('D8', profession),
        cell('E8', decimal, { rawType: 'number', format: { numberFormat: 'percent' } }),
    ];
    const editor = await openWorkbook(t,
        view(1, [sheet('Inputs', cells('10.0', 'NONE', '0.5'), { layout })]),
        view(2, [sheet('Inputs', cells('14', 'ARTISAN', '0.625'), { layout })]));

    editor.select('A1');
    assert.equal(editor.value.readOnly, false);
    editor.select('B2');
    const choices = editor.element('cell-choices');
    assert.equal(choices.hidden, false);
    assert.equal(choices.value, '10');
    assert.deepEqual([...choices.options].map(option => option.value), ['', '0', '10', '14']);
    editor.choose('cell-choices', '14');
    assert.equal(editor.element('cell-B2').textContent, '14.00');
    editor.select('D8');
    assert.equal(choices.value, 'NONE');
    editor.choose('cell-choices', 'ARTISAN');
    assert.equal(editor.element('cell-D8').textContent, 'ARTISAN');

    editor.select('E8');
    assert.equal(editor.value.inputMode, 'decimal');
    assert.equal(choices.hidden, true);
    editor.edit('E8', '0.991');
    assert.match(editor.notice(), /Enter a number between 0 and 0\.99/);
    editor.save();
    assert.deepEqual(editor.methods(), ['GET']);
    editor.edit('E8', '0.625');
    assert.equal(editor.element('cell-E8').textContent, '62.50%');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Inputs', address: 'B2', value: '14' },
        { sheet: 'Inputs', address: 'D8', value: 'ARTISAN' },
        { sheet: 'Inputs', address: 'E8', value: '0.625' },
    ]);
});

function requiredInputs(version, cells = []) {
    const range = column => [{ startRow: 8, endRow: 8, startColumn: column, endColumn: column }];
    const entries = new Map([cell('A1', 'before'), cell('E8', 'before'), ...cells].map(entry => [entry.address, entry]));
    return view(version, [sheet('Sheet1', [...entries.values()], { layout: { validations: [
        { ranges: [{ startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }],
            choices: ['before', 'older', 'unrelated', 'local'], allowBlank: false },
        { ranges: range(5), choices: ['before', 'mixed'], allowBlank: false },
        { ranges: range(6), minimum: 1, maximum: 9, allowBlank: false },
        { ranges: range(7), choices: ['active', 'inactive'], allowBlank: false },
        { ranges: range(8), minimum: 1, maximum: 9, allowBlank: false },
    ] } })]);
}

test('Undo restores required blanks and invalid typed originals locally without writing a patch', async t => {
    const editor = await openWorkbook(t, requiredInputs(1, [cell('G8', 'retired'), cell('H8', '2')]));
    const grid = editor.element('grid');
    editor.select('F8');
    assert.match(editor.element('cell-state').textContent, /Undo can restore the original value only before saving/);
    clipboardEvent(grid, 'paste', new Map([['text/plain', '3\tactive\t2']]));
    assert.equal(editor.status(), 'Unsaved changes');
    editor.shortcut('Delete', {});
    assert.match(editor.notice(), /F8: Enter a whole number/);
    editor.element('undo').click();
    assert.equal(editor.status(), 'Saved');
    for (const [address, value] of [['F8', ''], ['G8', 'retired'], ['H8', '2']]) {
        editor.select(address);
        assert.equal(editor.value.value, value);
    }
    editor.element('redo').click();
    assert.equal(editor.status(), 'Unsaved changes');
    editor.element('undo').click();
    await editor.advance(1500);
    assert.deepEqual(editor.methods(), ['GET']);
});

test('Undo can cancel an unsafe local edit during an unrelated save and retain its Redo', async t => {
    const post = Promise.withResolvers();
    const saved = requiredInputs(2, [cell('A1', 'unrelated')]);
    const editor = await openWorkbook(t, requiredInputs(1), () => post.promise);
    editor.edit('A1', 'unrelated');
    editor.autoSave();
    await setImmediate();
    editor.edit('F8', '3');
    assert.equal(editor.element('undo').disabled, false);
    editor.element('undo').click();
    assert.equal(editor.value.value, '');
    editor.element('redo').click();
    assert.equal(editor.value.value, '3');
    editor.element('undo').click();
    post.resolve(Response.json(saved));
    await setImmediate();
    assert.equal(editor.status(), 'Autosaved');
    assert.equal(editor.element('undo').disabled, false);
    assert.equal(editor.element('redo').disabled, false);
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: 'unrelated' }]);
    editor.element('undo').click();
    editor.select('A1');
    assert.equal(editor.value.value, 'before');
});

test('saving a mixed transaction blocks and prunes Undo at the invalid original, preserving newer history', async t => {
    const post = Promise.withResolvers();
    const number = value => cell('F8', value, { rawType: 'number' });
    const editor = await openWorkbook(t, requiredInputs(1), () => post.promise,
        requiredInputs(3, [cell('A1', 'older'), cell('E8', 'mixed'), number('4')]),
        requiredInputs(4, [cell('A1', 'older'), cell('E8', 'mixed'), number('3')]));
    editor.edit('A1', 'older');
    editor.select('E8');
    clipboardEvent(editor.element('grid'), 'paste', new Map([['text/plain', 'mixed\t3']]));
    editor.autoSave();
    await setImmediate();
    assert.equal(editor.element('undo').disabled, true);
    assert.match(editor.notice(), /Undo for F8 is unavailable while its edit is saving/);
    editor.shortcut('z');
    assert.equal(editor.value.value, 'mixed');
    editor.edit('F8', '4');
    editor.element('undo').click();
    assert.equal(editor.value.value, '3');
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('redo').disabled, false);
    editor.element('redo').click();
    editor.edit('F8', '5');
    editor.element('undo').click();
    post.resolve(Response.json(requiredInputs(2, [cell('A1', 'older'), cell('E8', 'mixed'), number('3')])));
    await setImmediate();
    assert.equal(editor.status(), 'Unsaved changes');
    assert.match(editor.notice(), /Undo history was shortened/);
    assert.equal(editor.element('undo').disabled, false);
    assert.equal(editor.element('redo').disabled, false);
    assert.equal(editor.value.value, '4');
    editor.save();
    await setImmediate();
    editor.element('undo').click();
    assert.equal(editor.value.value, '3');
    assert.equal(editor.element('undo').disabled, true);
    assert.equal(editor.element('redo').disabled, false);
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests.slice(1).map(request => request.body.changes), [
        [{ sheet: 'Sheet1', address: 'A1', value: 'older' },
            { sheet: 'Sheet1', address: 'E8', value: 'mixed' },
            { sheet: 'Sheet1', address: 'F8', value: '3' }],
        [{ sheet: 'Sheet1', address: 'F8', value: '4' }],
        [{ sheet: 'Sheet1', address: 'F8', value: '3' }],
    ]);
});

test('a definite save rejection leaves Undo available for invalid original values', async t => {
    const editor = await openWorkbook(t, requiredInputs(1),
        () => Response.json({ error: 'Edit rejected.' }, { status: 400 }));
    editor.edit('F8', '3');
    editor.autoSave();
    await setImmediate();
    assert.equal(editor.status(), 'Save failed');
    assert.match(editor.notice(), /Edit rejected/);
    assert.equal(editor.element('undo').disabled, false);
    editor.element('undo').click();
    assert.equal(editor.value.value, '');
    assert.equal(editor.status(), 'Saved');
    await editor.advance(1500);
    assert.deepEqual(editor.methods(), ['GET', 'POST']);
});

test('an uncertain save keeps Undo blocked at the invalid original and preserves recovery', async t => {
    const editor = await openWorkbook(t, requiredInputs(1), offline);
    editor.edit('F8', '3');
    editor.autoSave();
    await setImmediate();
    assert.equal(editor.status(), 'Reload required');
    assert.match(editor.notice(), /may have saved your changes/);
    assert.equal(editor.element('undo').disabled, true);
    editor.shortcut('z');
    assert.equal(editor.value.value, '3');
    assert.deepEqual(editor.methods(), ['GET', 'POST']);
});

test('Undo during reconciliation omits an unsafe edit that the first save rejected', async t => {
    const reread = Promise.withResolvers();
    const editor = await openWorkbook(t, requiredInputs(1), conflict, () => reread.promise,
        requiredInputs(3, [cell('A1', 'local')]));
    editor.edit('A1', 'local');
    editor.edit('F8', '3');
    editor.autoSave();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST', 'GET']);
    editor.element('undo').click();
    assert.equal(editor.value.value, '');
    reread.resolve(Response.json(requiredInputs(2)));
    await setImmediate();
    assert.deepEqual(editor.requests[3].body.changes, [{ sheet: 'Sheet1', address: 'A1', value: 'local' }]);
    assert.equal(editor.status(), 'Autosaved');
    assert.equal(editor.element('undo').disabled, false);
    assert.equal(editor.element('redo').disabled, false);
});

async function openWorkbookWithResponder(t, initial, respond, { initialStatus = 'Saved', configureWindow } = {}) {
    t.mock.timers.enable({ apis: ['setTimeout', 'setInterval'] });
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id)
        .replaceAll('{{apiUrl}}', '/api/workbooks/' + id), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    closeAfterTest(t, window);
    const { document } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    document.documentElement.style.cssText =
        '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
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
    configureWindow?.(window);
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('save-status').textContent, initialStatus, element('notice-text').textContent);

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

test('selects and searches the expanded grid while keeping cells in the viewport', async t => {
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [
        cell('A1', 'near needle'), cell('BB5001', '5'), cell('DX10000', 'far needle'),
    ], { readOnlyRanges: [{ startRow: 9999, endRow: 9999, startColumn: 128, endColumn: 128 }] })]));
    const grid = editor.element('grid');
    const { defaultView: window } = grid.ownerDocument;
    const visibleCells = () => editor.element('rows').querySelectorAll('[role="gridcell"]').length;
    assert.equal(grid.getAttribute('aria-rowcount'), '10001');
    assert.equal(grid.getAttribute('aria-colcount'), '129');
    editor.shortcut('End', { ctrlKey: true, shiftKey: true });
    assert.equal(editor.element('address').value, 'A1:DX10000');
    assert.equal(editor.element('summary').textContent, 'Count: 3 · Sum: 5 · Average: 5');
    assert.equal(editor.element('cell-DX10000').getAttribute('aria-selected'), 'true');
    assert.ok(visibleCells() < 200);
    assert.equal(editor.element('cell-A1'), null);
    assert.ok(grid.scrollLeft > 15000 && grid.scrollTop > 270000);

    editor.select('DY10000');
    assert.match(editor.notice(), /within A1:DX10000/);
    editor.select('DX10001');
    assert.match(editor.notice(), /within A1:DX10000/);
    editor.select('$DX$9999');
    assert.equal(editor.value.readOnly, true);
    editor.select('DX10000');
    assert.equal(editor.value.readOnly, false);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-DX10000');
    editor.element('find').click();
    const find = editor.element('find-text');
    find.value = 'needle';
    find.dispatchEvent(new window.Event('input'));
    assert.equal(editor.element('find-result').textContent, '2 of 2');
    editor.element('find-next').click();
    assert.equal(editor.element('address').value, 'A1');
    editor.element('find-previous').click();
    assert.equal(editor.element('address').value, 'DX10000');
    assert.equal(editor.element('cell-DX10000').classList.contains('match'), true);
    assert.ok(visibleCells() < 200);
});

function scrollGrid(grid, left, top = 0) {
    const { defaultView: window } = grid.ownerDocument;
    const frames = [];
    window.requestAnimationFrame = callback => frames.push(callback);
    grid.scrollLeft = left;
    grid.scrollTop = top;
    grid.dispatchEvent(new window.Event('scroll'));
    frames.shift()();
}

test('horizontal scrolling retains overlapping cells and merges, with one grid ID per address', async t => {
    const layout = { frozenRows: 1, frozenColumns: 1,
        merges: [{ startRow: 2, endRow: 4, startColumn: 3, endColumn: 5 }] };
    const { element } = await openWorkbook(t, view(1, [sheet('Data', [cell('C2', 'merged')], { layout })]));
    const grid = element('grid');
    const pinned = element('cell-A1');
    const retained = element('cell-H5');
    const label = retained.firstElementChild;
    const merged = element('cell-C2');
    scrollGrid(grid, 64);
    scrollGrid(grid, 128);
    assert.equal(element('cell-B1'), null);
    assert.equal(element('cell-H5'), retained);
    assert.equal(retained.firstElementChild, label);
    scrollGrid(grid, 256);
    assert.equal(element('cell-C2'), merged);
    assert.equal(element('cell-E4'), null);
    scrollGrid(grid, 800);
    assert.equal(element('cell-C2'), null);
    assert.equal(element('cell-A1'), pinned);
    scrollGrid(grid, 0);
    assert.equal(element('cell-E4'), null);
    const ids = [...grid.querySelectorAll('[role=gridcell]')].map(node => node.id);
    assert.equal(new Set(ids).size, ids.length);
});

test('frozen panes follow hidden dimensions, navigation, zoom and sheet switches', async t => {
    const layout = { frozenRows: 2, frozenColumns: 2, rowHeights: { 2: 0 }, columnWidths: { 2: 0 } };
    const editor = await openWorkbook(t, view(1, [
        sheet('Data', [cell('A1', 'origin')], { layout }), sheet('Other', []),
    ]));
    const { element } = editor;
    const grid = element('grid');
    const selection = element('selection').style;
    const origin = element('cell-A1');
    editor.select('DX10000');
    assert.equal(element('cell-A1'), origin);
    assert.ok(element('cell-A10000').matches('.frozen-column'));
    assert.ok(element('cell-DX1').closest('.frozen-row'));
    assert.equal(element('cell-DX2'), null);
    assert.equal(element('cell-B1'), null);
    const scroll = [grid.scrollLeft, grid.scrollTop];
    editor.select('A1');
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], scroll);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A1');
    assert.equal(parseFloat(selection.left) - grid.scrollLeft, 46);
    assert.equal(parseFloat(selection.top) - grid.scrollTop, 28);
    editor.shortcut('ArrowRight', {});
    assert.equal(element('address').value, 'C1');
    assert.deepEqual([grid.scrollLeft, grid.scrollTop], [0, scroll[1]]);
    editor.shortcut('ArrowDown', {});
    assert.equal(element('address').value, 'C3');
    assert.equal(grid.scrollTop, 0);
    element('zoom-in').click();
    assert.equal(selection.top, '53px');
    assert.equal(selection.left, '116px');
    editor.switchSheet('Other');
    assert.equal(grid.querySelector('.frozen-row, .frozen-column'), null);
});

test('a freeze near the grid limit leaves the last cell reachable with bounded DOM size', async t => {
    const layout = { frozenRows: 9999, frozenColumns: 127 };
    const editor = await openWorkbook(t, view(1, [sheet('Data', [], { layout })]));
    editor.select('DX10000');
    const grid = editor.element('grid');
    assert.ok(grid.querySelectorAll('[role=gridcell]').length < 300);
    assert.ok(editor.element('cell-A1').matches('.frozen-row > .frozen-column'));
    assert.ok(editor.element('cell-DX10000').matches('.active'));
    assert.equal(editor.element('cell-B5000'), null);
});

test('a merged anchor crossing both pane boundaries contracts with the selection on scroll', async t => {
    const layout = { frozenRows: 1, frozenColumns: 1,
        merges: [{ startRow: 1, startColumn: 1, endRow: 3, endColumn: 3 }] };
    const { element } = await openWorkbook(t, view(1, [sheet('Data', [cell('A1', 'merged')], { layout })]));
    const grid = element('grid');
    const anchor = element('cell-A1');
    scrollGrid(grid, 100, 500);
    assert.equal(element('cell-A1'), anchor);
    for (const { style } of [anchor, element('selection')]) {
        assert.equal(style.width, '92px');
        assert.equal(style.height, '20px');
    }
});

test('retains the anchor of a sheet-sized merge at the far scroll position', async t => {
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [cell('A1', 'merged')], { layout: {
        merges: [{ startRow: 1, startColumn: 1, endRow: 10000, endColumn: 128 }],
    } })]));
    const grid = editor.element('grid');
    const { defaultView: window } = grid.ownerDocument;
    const frames = [];
    window.requestAnimationFrame = callback => frames.push(callback);
    grid.scrollLeft = 7000;
    grid.scrollTop = 100000;
    grid.dispatchEvent(new window.Event('scroll'));
    assert.equal(frames.length, 1);
    frames[0]();
    assert.equal(editor.element('rows').querySelectorAll('[role="gridcell"]').length, 1);
    assert.equal(editor.element('cell-A1').getAttribute('aria-rowspan'), '10000');
    assert.equal(editor.element('cell-A1').getAttribute('aria-colspan'), '128');
    editor.select('DX10000');
    assert.equal(editor.element('address').value, 'A1');
});

test('clearing the full grid saves only its populated editable cells', async t => {
    const original = view(1, [sheet('Sheet1', [
        cell('A1', 'near'), cell('BB5001', 'keep', { readOnly: true }), cell('DX10000', 'far'),
    ])]);
    const updated = view(2, [sheet('Sheet1', [cell('BB5001', 'keep', { readOnly: true })])]);
    const editor = await openWorkbook(t, original, updated);
    editor.select('A1:DX10000');
    editor.shortcut('Delete', {});
    assert.equal(editor.notice(), 'Skipped 1 read-only cell.');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [
        { sheet: 'Sheet1', address: 'A1', value: '' },
        { sheet: 'Sheet1', address: 'DX10000', value: '' },
    ]);
});

test('arrow navigation writes selection only to the cells that change', async t => {
    const editor = await openWorkbook(t, base);
    const rows = editor.element('rows');
    const grid = editor.element('grid');
    const { MutationObserver } = grid.ownerDocument.defaultView;
    const observer = new MutationObserver(() => {});
    t.after(() => observer.disconnect());
    observer.observe(rows, { subtree: true, attributes: true, attributeFilter: ['aria-selected'] });
    const query = t.mock.method(rows, 'querySelectorAll');
    const changed = () => observer.takeRecords().map(record => record.target.id).sort();

    editor.shortcut('ArrowRight', {});
    assert.deepEqual(changed(), ['cell-A1', 'cell-B1']);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-B1');
    assert.equal(editor.element('cell-A1').classList.contains('active'), false);
    assert.equal(editor.element('cell-B1').classList.contains('active'), true);

    editor.shortcut('ArrowRight', { shiftKey: true });
    assert.deepEqual(changed(), ['cell-C1']);
    assert.equal(editor.element('address').value, 'B1:C1');
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'true');
    editor.shortcut('ArrowLeft', { shiftKey: true });
    assert.deepEqual(changed(), ['cell-C1']);
    assert.equal(editor.element('cell-C1').getAttribute('aria-selected'), 'false');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-B1');
    assert.equal(query.mock.callCount(), 0);
});

test('vertical scrolling retains rows, pending formatting, and merged anchors with find highlights', async t => {
    const initial = view(1, [
        sheet('Sheet1', [cell('A1', 'needle anchor'), cell('C8', 'needle retained'), cell('C19', 'needle incoming')], {
            layout: {
                rowHeights: { 2: 0 }, columnWidths: { 2: 0 },
                merges: [{ startRow: 1, startColumn: 1, endRow: 8, endColumn: 2 }],
            },
        }),
        sheet('Sheet2', [cell('C8', 'other sheet')]),
    ]);
    const editor = await openWorkbook(t, initial);
    const grid = editor.element('grid');
    const rows = editor.element('rows');
    const { defaultView: window } = grid.ownerDocument;
    const frames = [];
    window.requestAnimationFrame = callback => frames.push(callback);
    function scroll(top) {
        grid.scrollTop = top;
        grid.dispatchEvent(new window.Event('scroll'));
        grid.dispatchEvent(new window.Event('scroll'));
        assert.equal(frames.length, 1);
        frames.shift()();
    }

    editor.shortcut('ArrowRight', {});
    assert.equal(editor.element('address').value, 'C1');
    editor.shortcut('ArrowDown', {});
    assert.equal(editor.element('address').value, 'C3');
    editor.select('C8');
    editor.element('bold').click();
    editor.select('A1');
    editor.element('find').click();
    const find = editor.element('find-text');
    find.value = 'needle';
    find.dispatchEvent(new window.Event('input'));

    const anchor = editor.element('cell-A1');
    const retained = editor.element('cell-C8');
    const retainedRow = retained.parentElement;
    assert.equal(anchor.getAttribute('aria-rowspan'), '8');
    assert.equal(anchor.getAttribute('aria-colspan'), '2');
    assert.equal(editor.element('cell-C19'), null);
    assert.equal(editor.element('cell-C2'), null);
    assert.equal(editor.element('cell-B9'), null);

    scroll(100);
    assert.equal(editor.element('cell-C1'), null);
    assert.equal(editor.element('cell-A1'), anchor);
    assert.equal(editor.element('cell-C8'), retained);
    assert.equal(retained.parentElement, retainedRow);
    assert.equal(retained.style.fontWeight, 'bold');
    assert.equal(retained.classList.contains('match'), true);
    assert.equal(editor.element('cell-C19').classList.contains('match'), true);
    assert.equal(anchor.classList.contains('match'), true);
    assert.equal(anchor.getAttribute('aria-selected'), 'true');
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A1');
    const rowIndices = [...rows.children].map(row => Number(row.getAttribute('aria-rowindex')));
    assert.deepEqual(rowIndices, rowIndices.toSorted((first, second) => first - second));

    scroll(260);
    assert.equal(editor.element('cell-A1'), null);
    assert.equal(grid.hasAttribute('aria-activedescendant'), false);
    scroll(0);
    assert.equal(editor.element('cell-A1').classList.contains('active'), true);
    assert.equal(grid.getAttribute('aria-activedescendant'), 'cell-A1');
    assert.equal(editor.element('cell-C8').style.fontWeight, 'bold');

    editor.switchSheet('Sheet2');
    assert.equal(editor.element('cell-C8').textContent, 'other sheet');
    assert.equal(editor.element('cell-C8').classList.contains('match'), false);
    editor.switchSheet('Sheet1');
    assert.equal(editor.element('cell-C8').textContent, 'needle retained');
    assert.equal(editor.element('cell-C8').style.fontWeight, 'bold');
    assert.equal(editor.element('cell-C8').classList.contains('match'), true);
    editor.element('find').click();
    assert.equal(editor.element('cell-A1').classList.contains('match'), false);
    assert.equal(editor.element('cell-C8').classList.contains('match'), false);
    assert.equal(editor.element('cell-A1').classList.contains('active'), true);
});

test('drag updates selection immediately and computes range details once on mouseup outside the grid', async t => {
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', [
        cell('A1', '1', { format: { bold: true } }), cell('B1', '2'), cell('C2', '3'),
    ])]));
    const bold = editor.element('bold');
    const writes = t.mock.method(bold, 'setAttribute');
    const start = editor.element('cell-A1');
    const last = editor.element('cell-C2');
    mouse(start, 'mousedown');
    mouse(editor.element('cell-B1'), 'mousemove', { buttons: 1 });
    mouse(last, 'mousemove', { buttons: 1 });
    assert.equal(editor.element('address').value, 'A1:C2');
    assert.equal(last.getAttribute('aria-selected'), 'true');
    assert.equal(editor.element('summary').textContent, '');
    assert.equal(writes.mock.callCount(), 0);

    mouse(start.ownerDocument.body, 'mouseup');
    assert.equal(editor.element('summary').textContent, 'Count: 3 · Sum: 6 · Average: 2');
    assert.equal(bold.getAttribute('aria-pressed'), 'mixed');
    assert.equal(writes.mock.callCount(), 1);
    mouse(editor.element('cell-D3'), 'mousemove', { buttons: 1 });
    assert.equal(editor.element('address').value, 'A1:C2');
});

test('custom numeric formatting and font family strings are reused when rows are recreated', async t => {
    const format = { numberFormat: 'custom' };
    const initial = view(1, [sheet('Sheet1', [
        cell('A1', '1234.5', { rawType: 'number', format }),
        cell('A2', '42', { rawType: 'number', format }),
        cell('B1', '0.125', { rawType: 'number', format, appearanceId: 1 }),
    ], { layout: { appearances: [
        { fontName: 'Cambria', numberCode: '#,##0.000" kg"' },
        { fontName: 'Consolas', numberCode: '0.0%' },
    ] } })]);
    let numberFormatCount = 0;
    const escapedFonts = [];
    const editor = await openWorkbookWithResponder(t, initial, () => undefined, {
        configureWindow(window) {
            window.Intl.NumberFormat = class extends window.Intl.NumberFormat {
                constructor(...args) {
                    super(...args);
                    numberFormatCount++;
                }
            };
            window.CSS = { escape(name) { escapedFonts.push(name); return name; } };
        },
    });
    const firstCell = editor.element('cell-A1');
    editor.select('A500');
    assert.equal(editor.element('cell-A1'), null);
    editor.select('A1');
    assert.notEqual(editor.element('cell-A1'), firstCell);
    assert.equal(editor.element('cell-A1').textContent, '1,234.500 kg');
    assert.equal(editor.element('cell-A2').textContent, '42.000 kg');
    assert.equal(editor.element('cell-B1').textContent, '12.5%');
    assert.equal(editor.element('cell-A1').style.fontFamily, 'Cambria, serif');
    assert.equal(editor.element('cell-B1').style.fontFamily, 'Consolas, monospace');
    assert.equal(numberFormatCount, 2);
    assert.deepEqual(escapedFonts, ['Cambria', 'Consolas']);
});

test('sectioned custom number formats display grouped amounts, percentages and formula results', async t => {
    const format = { numberFormat: 'custom' };
    const examples = [
        ['A1', '71.09999999999999', '71.10', 0, '=SUM(71,0.1)'],
        ['A2', '-1234.567', '(1,234.57)', 0],
        ['A3', '-0', '0.00', 0],
        ['A4', '-2.125', '(2.13)', 0],
        ['B1', '0.125', '12.5%', 1],
        ['B2', '-0.125', '(12.5%)', 1],
        ['B3', '0', '0.0%', 1],
        ['C1', '1234.5', '1,235', 2],
        ['C2', '-1234.5', '(1,235)', 2],
        ['C3', '0', '0', 2],
        ['D1', '121.5333333333333', '121.5', 3, '=364.6/3'],
        ['D2', '-1234.56', '(1,234.6)', 3],
        ['D3', '0', '0.0', 3],
    ];
    const cells = examples.map(([address, raw, , appearanceId, formula]) => cell(address, raw, {
        rawType: formula ? 'formula' : 'number', format, appearanceId,
        ...(formula && { formula, calculated: true, resultType: 'number' }),
    }));
    cells.push(cell('E1', '71.09999999999999', { format, appearanceId: 0 }));
    const layout = {
        appearances: [
            '#,##0.00;[Red](#,##0.00);0.00',
            '0.0%;[Red](0.0%);0.0%',
            '#,##0;[Red](#,##0);0',
            '#,##0.0;[Red](#,##0.0);0.0',
        ].map(numberCode => ({ numberCode })),
        conditionalFormats: [{
            range: { startRow: 2, startColumn: 1, endRow: 2, endColumn: 1 },
            priority: 1, comparison: { operator: 'greaterThan', first: -1234.568 }, color: '#123456',
        }],
    };
    const original = view(1, [sheet('Sheet1', cells, { layout })]);
    const rawEdit = '-8.759999999';
    const savedCells = cells.map(entry => entry.address === 'A4' ? { ...entry, value: rawEdit } : entry);
    const editor = await openWorkbook(t, original, view(2, [sheet('Sheet1', savedCells, { layout })]));
    const gridCell = address => editor.element('cell-' + address);
    for (const [address, raw, expected, , formula] of examples) {
        assert.equal(gridCell(address).textContent, expected, address);
        editor.select(address);
        assert.equal(editor.value.value, formula ?? raw, address);
    }
    assert.equal(gridCell('E1').textContent, '71.09999999999999');
    const labelColor = address => gridCell(address).firstElementChild.style.color;
    assert.equal(labelColor('A2'), 'var(--conditional-color, #ff0000)');
    assert.equal(gridCell('A2').style.getPropertyValue('--conditional-color'), '#123456');
    assert.equal(labelColor('A4'), 'var(--conditional-color, #ff0000)');
    assert.equal(gridCell('A4').style.getPropertyValue('--conditional-color'), '');
    assert.equal(labelColor('A3'), '');

    editor.select('A1:A2');
    assert.equal(editor.element('summary').textContent, 'Count: 2 · Sum: -1163.467 · Average: -581.7335');
    editor.element('find').click();
    const find = editor.element('find-text');
    const { Event } = find.ownerDocument.defaultView;
    for (const [query, address, count] of [['71.10', 'A1', 1], ['(1,234.57)', 'A2', 1], ['71.09999999999999', 'A1', 2]]) {
        editor.select(address);
        find.value = query;
        find.dispatchEvent(new Event('input'));
        assert.equal(editor.element('address').value, address);
        assert.equal(editor.element('find-result').textContent, '1 of ' + count);
    }
    editor.element('find-close').click();

    editor.edit('A4', '0.125');
    assert.equal(gridCell('A4').textContent, '0.13');
    assert.equal(labelColor('A4'), '');
    editor.edit('A4', rawEdit);
    assert.equal(gridCell('A4').textContent, '(8.76)');
    assert.equal(labelColor('A4'), 'var(--conditional-color, #ff0000)');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.requests[1].body.changes, [{ sheet: 'Sheet1', address: 'A4', value: rawEdit }]);
    assert.equal(editor.status(), 'Saved');
});

test('sectioned custom number formats fall back for unsupported codes as a whole', async t => {
    const formats = [
        ['0.0;[Red](0.00);0.000', '0', '0.000'],
        ['0.0;(0.00)', '-1.234', '(1.23)'],
        ['0.0" ; kg"', '-1.234', '-1.2 ; kg'],
        ['0.0;[Red][<0](0.0);0.0', '1.234', '1.234'],
        ['0.0;[Blue](0.0);0.0', '-1.234', '-1.234'],
        ['0.0;[Red](0.0);[Red]0.0', '-1.234', '-1.234'],
        ['0.0" ; kg";[Red](0.0);0.0', '1.234', '1.234'],
        ['0.0\\;0.0;0.0', '1.234', '1.234'],
        ['0.0;[Red](0.0);0.0;@', '-1.234', '-1.234'],
        [123, '-1.234', '-1.234'],
    ];
    const cells = formats.map(([, raw], index) => cell('A' + (index + 1), raw, {
        rawType: 'number', appearanceId: index, format: { numberFormat: 'custom' },
    }));
    const layout = { appearances: formats.map(([numberCode]) => ({ numberCode })) };
    const editor = await openWorkbook(t, view(1, [sheet('Sheet1', cells, { layout })]));
    for (const [index, [code, , expected]] of formats.entries()) {
        const label = editor.element('cell-A' + (index + 1)).firstElementChild;
        assert.equal(label.textContent, expected, code);
        assert.equal(label.style.color, '', code);
    }
});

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

function clipboardEvent(grid, type, data = new Map()) {
    const event = new grid.ownerDocument.defaultView.Event(type, { bubbles: true, cancelable: true });
    Object.defineProperty(event, 'clipboardData', { value: {
        types: [...data.keys()],
        getData: format => data.get(format) ?? '',
        setData: (format, value) => data.set(format, value),
    } });
    grid.dispatchEvent(event);
    assert.equal(event.defaultPrevented, true);
    return data;
}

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
    assert.equal(editor.element('editor-color-palette'), null);
    assert.equal(document.activeElement, editor.element('grid'));
    assert.equal(editor.element('cell-A1').style.fontWeight, 'bold');
    assert.equal(editor.element('fill-color-tool').dataset.state, 'none');
    assert.equal(editor.element('no-fill').disabled, true);
    const palette = open();
    const none = palette.querySelector('.editor-color-reset');
    assert.equal(none.textContent, 'No fill');
    assert.equal(none.getAttribute('aria-disabled'), 'true');
    assert.equal(none.getAttribute('aria-pressed'), 'false');
    assert.equal(document.activeElement, palette.querySelector(checked));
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
    assert.equal(grid.ownerDocument.activeElement, value);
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
