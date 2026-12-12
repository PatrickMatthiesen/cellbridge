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
    return { name, cells, readOnly: false, readOnlyRanges: [], ...options };
}

function view(number, sheets, options = {}) {
    return { name: 'Test workbook', version: 'v' + number, csrfToken: 'token-' + number,
        canEdit: true, mergeScope: 'generation-and-sheets', sheets, ...options };
}

const conflict = () => Response.json({ error: 'The workbook changed.' }, { status: 409 });
const offline = () => { throw new Error('Connection lost'); };
const base = view(1, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'before')])]);
const fresh = view(2, [sheet('Sheet1', [cell('A1', 'original'), cell('B1', 'peer')])]);
const saved = view(3, [sheet('Sheet1', [cell('A1', 'local'), cell('B1', 'peer')])]);

async function openWorkbook(t, ...responses) {
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id)
        .replaceAll('{{apiUrl}}', '/api/workbooks/' + id), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only',
    });
    t.after(() => window.close());
    const { document } = window;
    const element = id => document.getElementById(id);
    const grid = element('grid');
    grid.style.cssText = '--row-height: 28px; --column-width: 126px; --cell-font: 14px; --row-header: 46px;';
    grid.scrollTo = () => { grid.scrollLeft = grid.scrollTop = 0; };
    Object.defineProperties(grid, { clientWidth: { value: 740 }, clientHeight: { value: 300 } });
    const requests = [];
    window.TextEncoder = TextEncoder;
    window.ResizeObserver = class { observe() {} };
    window.fetch = async (_url, { method, headers, body }) => {
        const response = responses[requests.length];
        requests.push({ method, token: headers.get('X-CellBridge-CSRF'), body: body && JSON.parse(body) });
        return typeof response === 'function' ? response() : Response.json(response);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.equal(element('save-status').textContent, 'Saved');

    const value = element('value');
    return {
        element, requests, value,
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

test('a legacy view without scope makes no recovery read', async t => {
    const editor = await openWorkbook(t, { ...base, mergeScope: undefined }, conflict);
    editor.edit('A1', 'local');
    editor.save();
    await setImmediate();
    assert.deepEqual(editor.methods(), ['GET', 'POST']);
    assert.equal(editor.value.value, 'local');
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
