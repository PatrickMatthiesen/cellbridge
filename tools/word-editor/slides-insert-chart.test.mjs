import assert from 'node:assert/strict';
import { test } from 'node:test';
import { setImmediate } from 'node:timers/promises';
import { JSDOM } from 'jsdom';
import { assertNoNode, assertSameNode, closeAfterTest, readAsset } from './test-assets.mjs';

const [html, ...scripts] = await Promise.all(['Slides.html', 'editor-session.js', 'editor-toolbar.js',
    'editor-commands.js', 'editor-menu.js', 'editor-colors.js', 'workbook-charts.js', 'slides.js'].map(readAsset));

async function editor(t, reply) {
    const { window } = new JSDOM(html, { url: 'https://cellbridge.test/slides', runScripts: 'outside-only' });
    closeAfterTest(t, window);
    window.TextEncoder = TextEncoder;
    window.matchMedia = () => Object.assign(new window.EventTarget(), { matches: false });
    const edits = [];
    window.fetch = async (_, options) => {
        const shapes = [];
        if (options.body) {
            const { edit } = JSON.parse(options.body);
            edits.push(edit);
            if (reply) return reply;
            const { type, title, categories, series } = edit.chart;
            shapes.push({ id: 8, x: 10, y: 10, width: 250, height: 150, fontSize: 12, paragraphs: [],
                chart: { kind: type, title, labels: categories, series } });
        }
        return Response.json({ name: 'Deck', canEdit: true, version: 'v' + edits.length, csrfToken: 'csrf',
            history: 'h' + edits.length, deck: { width: 400, height: 300, slides: [
                { slideId: 256, shapes }, { slideId: 314, shapes: [] },
            ] } });
    };
    for (const script of scripts) window.eval(script);
    await setImmediate();
    const get = selector => window.document.querySelector(selector);
    assert.equal(get('#save-status').textContent, 'Saved', get('#message').textContent);
    const button = get('#insert-chart'), dialog = get('#insert-chart-dialog');
    const cell = label => dialog.querySelector(`input[aria-label="${label}"]`);
    return {
        get, edits, button, dialog, cell,
        type: value => dialog.querySelector(`input[value="${value}"]`).click(),
        key: (field, key) => field.dispatchEvent(new window.KeyboardEvent('keydown', { bubbles: true, cancelable: true, key })),
        input(field, value) {
            field.value = value;
            field.dispatchEvent(new window.Event('input', { bubbles: true }));
        },
        paste(text) {
            const paste = new window.Event('paste', { bubbles: true, cancelable: true });
            paste.clipboardData = { getData: () => text };
            assert.equal(cell('Series 1').dispatchEvent(paste), false);
        },
        submit: () => dialog.querySelector('button[value="apply"]').click(),
        error: () => dialog.querySelector('.dialog-error').textContent,
    };
}

test('keyboard opens an anchored panel and a TSV paste submits a single chart for the current slide', async t => {
    const { button, dialog, edits, get, key, input, type, cell, paste, submit, error } = await editor(t);
    key(button, 'ArrowDown');
    assert.ok(dialog.matches('[open][data-editor-panel]'));
    assertSameNode(dialog.ownerDocument.activeElement, get('#insert-chart-types :checked'));
    type('line');
    input(get('#insert-chart-title'), 'Sales');
    paste('\tWest\tEast\r\nJan\t12\t-3.5\r\nFeb\t1e2\t0\r\n');
    input(cell('Series 2'), 'Central');
    input(cell('Category 2'), 'March');
    input(cell('Category 2, series 1'), '24');
    assert.equal(edits.length, 0);
    submit();
    await setImmediate();
    assert.deepEqual(edits, [{ kind: 'insertChart', slide: 0, slideId: 256, chart: {
        type: 'line', title: 'Sales', categories: ['Jan', 'March'],
        series: [{ name: 'West', values: [12, 24] }, { name: 'Central', values: [-3.5, 0] }],
    } }]);
    assert.equal(dialog.open, false, error());
    assert.ok(get('#canvas .shape-chart svg'));
});

test('changing dimensions and previewing pie preserves hidden cells until one series is submitted', async t => {
    const { button, dialog, edits, get, input, type, cell, submit } = await editor(t);
    button.click();
    input(get('#insert-chart-categories'), '5');
    input(cell('Category 5, series 2'), '81');
    input(cell('Category 5, series 1'), '9');
    input(get('#insert-chart-categories'), '4');
    type('pie');
    assertNoNode(cell('Series 2'));
    assert.equal(get('#insert-chart-series').disabled, true);
    type('bar');
    input(get('#insert-chart-categories'), '5');
    assert.equal(cell('Category 5, series 2').value, '81');
    type('pie');
    submit();
    await setImmediate();
    assert.equal(dialog.open, false);
    assert.equal(edits[0].chart.type, 'pie');
    assert.equal(edits[0].chart.series.length, 1);
    assert.deepEqual(edits[0].chart.series[0].values, [12, 18, 15, 24, 9]);
});

test('a pasted replacement can be undone and Enter moves between values without inserting', async t => {
    const { button, dialog, get, cell, input, key, paste, edits } = await editor(t);
    button.click();
    input(cell('Category 1, series 1'), '84');
    paste('Category\tRevenue\nApril\t123');
    assert.equal(cell('Series 1').value, 'Revenue');
    get('#insert-chart-undo-paste').click();
    assert.equal(cell('Category 1, series 1').value, '84');
    assert.equal(cell('Series 2').value, 'South');
    assert.equal(key(cell('Category 1, series 1'), 'Enter'), false);
    assertSameNode(dialog.ownerDocument.activeElement, cell('Category 2, series 1'));
    assert.equal(edits.length, 0);
});

test('a full 50 by 6 table uses the second slide ID and keeps precision at the limits', async t => {
    const { get, button, type, input, paste, submit, edits } = await editor(t);
    get('#next').click();
    button.click();
    type('bar');
    input(get('#insert-chart-title'), '😀'.repeat(60));
    const rows = Array.from({ length: 50 }, (_, i) => [i + 1, 0, 1e100, -1e100, 3e-308, 123456789012345, i].join('\t'));
    paste(['Category\tA\tB\tC\tD\tE\tF', ...rows].join('\n'));
    submit();
    await setImmediate();
    const [{ slide, slideId, chart }] = edits;
    assert.deepEqual([slide, slideId, chart.type], [1, 314, 'bar']);
    assert.equal(chart.categories.length, 50);
    assert.deepEqual(chart.series.map(item => item.values.at(-1)), [0, 1e100, -1e100, 3e-308, 123456789012345, 49]);
});

test('invalid labels, numbers and malformed pastes leave the draft editable and never save', async t => {
    const { button, dialog, edits, get, input, cell, paste, submit, error } = await editor(t);
    button.click();
    for (const text of ['\tRate\nQ1\t1\t2', '\tRate\nQ1\t0.1234567890123456', '\t\nQ1\t2',
        '\tRate\n' + 'Q1\t1\n'.repeat(51), '\tA\tB\tC\tD\tE\tF\tG\nQ1\t1\t2\t3\t4\t5\t6\t7']) {
        paste(text);
        assert.ok(error());
        assert.equal(cell('Series 1').value, 'North');
    }
    for (const field of [get('#insert-chart-title'), cell('Series 2'), cell('Category 2')]) {
        const original = field.value;
        for (const text of [' ', 'abc\u0003', '_x0041_', 'a'.repeat(119) + '😀']) {
            input(field, text);
            submit();
            assert.match(error(), /120/);
        }
        input(field, original);
    }
    for (const text of ['', '1e-310', '1e-999', '-1.1e100', '1000000000000001', 'Infinity', '0x10']) {
        input(cell('Category 1, series 1'), text);
        submit();
        assert.match(error(), /15 significant digits/);
    }
    await setImmediate();
    assert.ok(dialog.open);
    assert.equal(edits.length, 0);
});

test('outside clicks, Escape and navigation keep changed drafts on their original slide until canceled', async t => {
    const { button, dialog, get, key, cell, input, submit, error, edits } = await editor(t);
    button.click();
    input(cell('Category 1'), 'Custom');
    assert.equal(get('#save-status').textContent, 'Draft');
    key(cell('Category 1'), 'Escape');
    assert.ok(dialog.open);
    get('#next').click();
    assert.ok(dialog.open);
    submit();
    assert.match(error(), /selection changed/);
    assert.equal(cell('Category 1').value, 'Custom');
    dialog.querySelector('[value="cancel"]').click();
    await setImmediate();
    assert.equal(edits.length, 0);
    button.click();
    assert.equal(cell('Category 1').value, 'Q1');
    assert.equal(get('#save-status').textContent, 'Saved');
    key(cell('Category 1'), 'Escape');
    assert.equal(dialog.open, false);
});

test('save locks the chart and a rejected edit retains the data for correction', async t => {
    const pending = Promise.withResolvers();
    const { button, dialog, cell, input, submit, edits, error, key } = await editor(t, pending.promise);
    button.click();
    input(cell('Category 1'), 'Custom');
    submit();
    await setImmediate();
    assert.ok(cell('Series 1').matches(':disabled'));
    key(dialog, 'Escape');
    submit();
    assert.equal(edits.length, 1);
    pending.resolve(Response.json({ error: 'Cannot add a chart.' }, { status: 422 }));
    await setImmediate();
    assert.match(error(), /Cannot add a chart/);
    assert.equal(cell('Category 1').value, 'Custom');
    assert.ok(!cell('Series 1').matches(':disabled'));
    assert.ok(dialog.open);
    input(cell('Category 1, series 1'), 'unfinished');
    const recovery = dialog.ownerDocument.getElementById('editor-recovery');
    recovery.showModal ??= () => { recovery.open = true; };
    dialog.querySelector('[aria-controls="editor-recovery"]').click();
    const report = recovery.querySelector('textarea').value;
    assert.match(report, /Custom\t12\t9/);
    assert.match(report, /Custom\tunfinished\t9/);
});
