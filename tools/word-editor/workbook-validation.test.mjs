import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';

const assets = new URL('../../src/CellBridge.Editors.AspNetCore/Assets/', import.meta.url);
const [markup, ...scripts] = await Promise.all([
    'Workbook.html', 'editor-toolbar.js', 'editor-commands.js', 'workbook-client.js', 'workbook-summary.js',
    'workbook-charts.js', 'editor-session.js', 'workbook.js',
].map(name => readFile(new URL(name, assets), 'utf8')));
const id = '19e24826-d120-4747-9e4b-c67676760c17';

async function openWorkbook(t, initial, ...responses) {
    const url = '/api/workbooks/' + id;
    const { window } = new JSDOM(markup.replaceAll('{{documentId}}', id).replaceAll('{{apiUrl}}', url), {
        url: 'https://cellbridge.test/workbook/' + id, runScripts: 'outside-only', pretendToBeVisual: true,
    });
    t.after(() => window.close());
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
        if (!this.isConnected || this.closest('[hidden], [inert]')) return [];
        return [new window.DOMRect(0, 0, 32, 32)];
    };

    const dialog = element('structure-dialog');
    const requests = [];
    window.fetch = async (_, { body }) => {
        requests.push({ body: body && JSON.parse(body) });
        const reply = requests.length === 1 ? initial : responses[requests.length - 2];
        assert.ok(reply, 'Unexpected workbook request');
        return typeof reply === 'function' ? reply() : Response.json(reply);
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    assert.ok(element('address').value, element('notice-text').textContent);
    function input(field, value) {
        field.value = value;
        field.dispatchEvent(new Event('input', { bubbles: true }));
    }
    function key(key, modifiers = {}, target = grid) {
        target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...modifiers }));
    }
    return {
        window, element, document, dialog, grid, requests, input, key,
        select(range) {
            const box = element('address');
            box.focus();
            box.value = range;
            key('Enter', {}, box);
        },
        open() {
            element('data-validation').click();
            assert.ok(dialog.open);
        },
        field(name, value) { input(element('validation-' + name), value); },
        async apply() {
            assert.equal(element('structure-apply').disabled, false, element('validation-error').textContent);
            element('structure-apply').click();
            await setImmediate();
        },
    };
}

const range = (startRow, startColumn, endRow = startRow, endColumn = startColumn) =>
    ({ startRow, startColumn, endRow, endColumn });
const decimal = {
    type: 'decimal', decimal: true, operator: 'between', formula1: '0', formula2: '1000000000',
    minimum: 0, maximum: 1000000000, allowBlank: false, ranges: [range(8, 4)], editable: true,
    error: 'Check the input. Enter a value between 0 and 1000000000.',
};

function view(revision, validations = [], layout = {}) {
    return {
        name: 'Planning', canWrite: true, canEdit: true, version: 'v' + revision, csrfToken: 'token',
        ...(revision > 1 && { history: 'h' + revision }),
        sheets: [{ name: 'Overview', readOnly: false, cells: [], readOnlyRanges: [],
            layout: { canEditValidations: true, validations, ...layout } }],
    };
}

test('Data validation opens from the palette beside the selected merge and saves and removes only its original rule', async t => {
    const merged = { merges: [range(8, 4, 8, 6)] };
    const changed = { ...decimal, formula1: '-1.25', minimum: -1.25 };
    const workbook = await openWorkbook(t, view(1, [decimal], merged), view(2, [changed], merged),
        view(3, [], merged), view(4, [changed], merged), view(5, [], merged));
    const { document, element, dialog, requests, field, key } = workbook;
    workbook.select('F8');
    element('cell-D8').getBoundingClientRect = () => ({ top: 100, left: 80, right: 300, bottom: 130 });
    key('q', { altKey: true });
    const search = document.querySelector('.editor-command-input');
    workbook.input(search, 'Data validation');
    key('Enter', {}, search);
    assert.ok(dialog.hasAttribute('data-editor-panel'));
    assert.equal(dialog.style.left, '305px');
    assert.equal(document.activeElement, element('validation-type'));
    assert.equal(element('structure-selection').textContent, 'Overview · D8');
    assert.equal(element('validation-formula2').value, '1000000000');
    assert.equal(element('validation-allow-blank').checked, false);
    assert.equal(element('structure-apply').disabled, true);
    field('formula1', '-1.25');
    assert.equal(element('remove-validation').disabled, true);
    await workbook.apply();
    assert.deepEqual(requests[1].body.edit, { kind: 'setValidation', sheet: 'Overview', range: 'D8',
        validation: { type: 'decimal', operator: 'between', formula1: '-1.25', formula2: '1000000000', allowBlank: false } });
    assert.equal(dialog.open, false);
    assert.match(element('notice-text').textContent, /Saved validation for Overview!D8/);
    workbook.open();
    element('remove-validation').click();
    await setImmediate();
    assert.deepEqual(requests[2].body.edit, { kind: 'removeValidation', sheet: 'Overview', range: 'D8' });
    assert.match(element('notice-text').textContent, /Removed validation/);
    element('undo').click();
    await setImmediate();
    assert.deepEqual(requests[3].body, { version: 'v3', history: 'h3', restore: 'h3' });
    workbook.open();
    assert.equal(element('validation-formula1').value, '-1.25');
    element('structure-cancel').click();
    element('redo').click();
    await setImmediate();
    assert.deepEqual(requests[4].body, { version: 'v4', history: 'h4', restore: 'h4' });
});

test('invalid bounds, changed selections and server refusals keep the draft available for correction', async t => {
    const workbook = await openWorkbook(t, view(1),
        () => Response.json({ error: 'Cell B2 already contains an invalid value.' }, { status: 422 }),
        view(2, [{ ranges: [range(2, 2, 5, 3)], type: 'whole', operator: 'greaterThanOrEqual', formula1: '7',
            allowBlank: true, editable: true }]));
    const { element, field, requests } = workbook;
    workbook.select('C5:B2');
    workbook.open();
    field('type', 'whole');
    field('formula2', '20');
    for (const bad of ['3.1', '1,000', '0x10', '21', '1000000000000000']) {
        field('formula1', bad);
        assert.equal(element('structure-apply').disabled, true, bad);
        assert.equal(element('validation-error').hidden, false);
    }
    field('formula1', '9');
    field('operator', 'greaterThanOrEqual');
    assert.ok(element('validation-formula2').closest('[hidden]'));
    workbook.select('B2');
    assert.equal(element('structure-apply').disabled, true);
    workbook.select('B2:C5');
    await workbook.apply();
    assert.equal(element('structure-dialog').open, true);
    assert.equal(element('structure-message').getAttribute('role'), 'status');
    assert.match(element('structure-message').textContent, /Cell B2/);
    assert.equal(element('validation-formula1').value, '9');
    field('formula1', '7');
    await workbook.apply();
    assert.deepEqual(requests[2].body.edit, { kind: 'setValidation', sheet: 'Overview', range: 'B2:C5',
        validation: { type: 'whole', operator: 'greaterThanOrEqual', formula1: '7', allowBlank: true } });
    workbook.select('C3');
    workbook.open();
    assert.equal(element('structure-selection').textContent, 'Overview · B2:C5');
    assert.equal(element('validation-operator').value, 'greaterThanOrEqual');
});

test('literal lists retain their options and named lists use the workbook name without sending resolved values', async t => {
    const rule = { type: 'list', ranges: [range(1, 1)], literalList: true, choices: [' A ', 'B'], allowBlank: true, editable: true };
    const layout = { namedRanges: { Regions: 'B1:B2' }, canEditDropdowns: true };
    const named = { ...rule, choices: ['East', 'West'], literalList: false, sourceName: 'Regions', allowBlank: false };
    const workbook = await openWorkbook(t, view(1, [], layout), view(2, [rule], layout), view(3, [named], layout));
    const { element, field, requests } = workbook;
    workbook.open();
    field('type', 'list');
    for (const bad of ['One,Two', 'One\n', 'One\n\nTwo', '"'.repeat(128)]) {
        field('choices', bad);
        assert.equal(element('validation-choices').getAttribute('aria-invalid'), 'true');
        assert.equal(element('structure-apply').disabled, true);
    }
    field('choices', ' A \nB');
    await workbook.apply();
    assert.deepEqual(requests[1].body.edit.validation, { type: 'list', choices: [' A ', 'B'], allowBlank: true });
    assert.equal(element('dropdown').disabled, false);
    assert.equal(element('cell-choices').hidden, false);
    workbook.open();
    assert.equal(element('validation-choices').value, ' A \nB');
    field('source', 'Regions');
    element('validation-allow-blank').click();
    await workbook.apply();
    assert.deepEqual(requests[2].body.edit.validation, { type: 'list', sourceName: 'Regions', allowBlank: false });
    assert.equal(element('dropdown').disabled, true);
    assert.deepEqual([...element('cell-choices').options].map(option => option.value), ['East', 'West']);
    workbook.open();
    assert.equal(element('validation-source').value, 'Regions');
    assert.ok(element('validation-choices').closest('[hidden]'));
});

test('validation authoring requires a supported sheet and a single editable rule or an available range', async t => {
    const initial = view(1, [{ ...decimal, editable: false }, { ...decimal, ranges: [range(2, 2, 4, 3)] }]);
    initial.sheets[0].readOnlyRanges.push(range(1, 1));
    initial.sheets.push({ name: 'Other', readOnly: false, cells: [], readOnlyRanges: [] });
    const workbook = await openWorkbook(t, initial);
    for (const selection of ['D8', 'B2:B4', 'B1:C3', 'A1', 'E1:F5001']) {
        workbook.select(selection);
        assert.equal(workbook.element('data-validation').disabled, true, selection);
    }
    for (const selection of ['B2', 'C4', 'B2:C4', 'E1:F5000']) {
        workbook.select(selection);
        assert.equal(workbook.element('data-validation').disabled, false, selection);
    }
    workbook.element('sheets').lastElementChild.click();
    assert.equal(workbook.element('data-validation').disabled, true);
    assert.equal(workbook.requests.length, 1);
});

test('numeric cell validation applies all eight operators including boundaries and whole-number checks', async t => {
    const cases = [
        ['between', '6', '5'], ['notBetween', '5', '6'], ['equal', '4', '3'], ['notEqual', '3', '2'],
        ['lessThan', '3', '2'], ['lessThanOrEqual', '4', '3'], ['greaterThan', '3', '4'], ['greaterThanOrEqual', '2', '3'],
    ];
    const rules = cases.map(([operator], i) => ({
        ranges: [range(i + 1, 1)], type: 'whole', operator, formula1: '3', ...(i < 2 && { formula2: '5' }), allowBlank: false,
    }));
    const { select, element, input, key } = await openWorkbook(t, view(1, rules));
    const editor = element('cell-editor');
    for (const [i, [operator, bad, good]] of cases.entries()) {
        const address = 'A' + (i + 1);
        select(address);
        key('F2');
        for (const value of ['3.5', bad]) {
            input(editor, value);
            key('Enter', {}, editor);
            assert.equal(editor.hidden, false, operator);
            assert.match(element('notice-text').textContent, /Enter a whole number/, operator);
        }
        input(editor, good);
        key('Enter', {}, editor);
        assert.equal(editor.hidden, true, operator);
        assert.equal(element('cell-' + address).textContent, good);
    }
});

test('a replaced rule after a preliminary cell save blocks the pending validation change', async t => {
    const saved = view(2, [{ ...decimal, formula1: '12', minimum: 12 }]);
    saved.sheets[0].cells.push({ address: 'A1', value: 'Updated', formula: null, rawType: 'string', readOnly: false });
    const workbook = await openWorkbook(t, view(1, [decimal]), saved);
    const { element, input, requests } = workbook;
    element('value').focus();
    input(element('value'), 'Updated');
    workbook.select('D8');
    workbook.open();
    workbook.field('formula1', '8');
    await workbook.apply();
    assert.equal(requests.length, 2);
    assert.equal(requests[1].body.changes[0].value, 'Updated');
    assert.match(element('structure-message').textContent, /range changed/);
    assert.equal(element('validation-formula1').value, '8');
    assert.equal(element('structure-apply').disabled, true);
});
