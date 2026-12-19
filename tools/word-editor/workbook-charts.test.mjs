import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';

const script = await readFile(new URL('../../src/CellBridge.Editors.AspNetCore/Assets/workbook-charts.js', import.meta.url), 'utf8');
const chart = {
    start: { row: 1, column: 1, x: 8, y: 4 },
    end: { row: 2, column: 2, x: 12, y: 6 },
    title: 'Saved results',
    kind: 'line',
    labels: ['May', 'Jun', 'Jul'],
    series: [{ name: 'Measured', values: [0.75, null, 0.25], color: '#00756B', dashed: true, markers: true }],
    usesSavedData: true,
    legend: true,
    format: '0%',
    minimum: 0,
    maximum: 1,
    majorUnit: 0.25
};

function render(t, source, columns = [60, 120, 470], rows = [36, 80, 460], options) {
    const { window } = new JSDOM('', { runScripts: 'outside-only' });
    t.after(() => window.close());
    window.eval(script);
    const fragment = window.CellBridgeWorkbookCharts.render([source], columns, rows, 125, options);
    window.document.body.append(fragment);
    return window.document.body;
}

test('line chart uses zoomed grid offsets, describes saved data, and leaves gaps', t => {
    const body = render(t, chart);
    const container = body.firstElementChild;
    assert.equal(container.style.left, '130px');
    assert.equal(container.style.top, '85px');
    assert.equal(container.style.width, '355px');
    assert.equal(container.style.height, '382.5px');
    assert.equal(container.style.pointerEvents, 'none');

    const graphic = container.querySelector('svg[role="img"]');
    assert.match(graphic.getAttribute('aria-label'), /Saved results.*Includes saved chart data/);
    const series = graphic.querySelector('path[stroke="#00756B"]');
    assert.equal(series.getAttribute('stroke-dasharray'), '5 4');
    assert.match(series.getAttribute('d'), /^M[^L]+M[^L]+$/);
    assert.equal(graphic.querySelectorAll('circle[r="3"]').length, 2);
    assert.match(graphic.textContent, /May.*Jun.*Jul.*Measured.*Includes saved chart data/);
});

test('refreshed points move the markers and remove the saved data footer', t => {
    const body = render(t, chart);
    const live = render(t, {
        ...chart, usesSavedData: false, series: [{ ...chart.series[0], values: [0.5, 0.25, 0.75] }]
    });
    const selector = 'svg[role="img"]';
    const graphic = live.querySelector(selector);
    assert.equal(graphic.getAttribute('aria-label'), 'Saved results. Line chart.');
    assert.doesNotMatch(graphic.textContent, /saved chart data/i);
    assert.equal(graphic.querySelectorAll('circle[r="3"]').length, 3);
    assert.notEqual(graphic.querySelector('circle[r="3"]').getAttribute('cy'),
        body.querySelector('circle[r="3"]').getAttribute('cy'));
});

test('a pending update has a visible and accessible status', t => {
    for (const [usesSavedData, status] of [[true, 'Saved data. Update pending'], [false, 'Chart update pending']]) {
        const body = render(t, { ...chart, usesSavedData }, undefined, undefined, { stale: true });
        const graphic = body.querySelector('svg[role="img"]');
        assert.ok(graphic.getAttribute('aria-label').includes(status));
        assert.equal(graphic.lastElementChild.textContent, status);
    }
});

test('horizontal bars use the saved category direction and percent ticks', t => {
    const body = render(t, {
        ...chart, kind: 'bar', labels: ['North', 'South', 'West'], reverseCategories: true, legend: false
    });
    const [first, second] = body.querySelectorAll('rect');
    assert.ok(Number(first.getAttribute('y')) < Number(second.getAttribute('y')));
    assert.match(body.textContent, /0%25%50%75%100%/);
    assert.match(body.textContent, /NorthSouthWest/);
});

test('column charts cluster series around zero and follow the category direction', t => {
    const body = render(t, {
        ...chart, kind: 'column', usesSavedData: false, reverseCategories: true, labels: ['East', 'West'],
        series: [
            { name: 'Measured', values: [0.5, null], color: '#00756B' },
            { name: 'Target', values: [-0.5, 0.75], color: '#934C38' }
        ],
        minimum: -1
    });
    const graphic = body.querySelector('svg');
    assert.equal(graphic.getAttribute('aria-label'), 'Saved results. Column chart.');
    const [positive, negative, west] = [...graphic.querySelectorAll('rect > title')].map(title => title.parentElement);
    const position = (element, axis) => Number(element.getAttribute(axis));
    assert.equal(position(positive, 'y') + position(positive, 'height'), position(negative, 'y'));
    assert.ok(position(west, 'x') < position(positive, 'x'));
    assert.ok(position(positive, 'x') < position(negative, 'x'));
    assert.equal(negative.textContent, 'Target, East: -50%');
    assert.match(graphic.querySelector('desc').textContent, /Target, East: -50%/);
    assert.match(graphic.textContent, /MeasuredTarget$/);
});

test('pie uses category swatches and absolute slice sizes while retaining signed values', t => {
    const body = render(t, {
        ...chart, kind: 'pie', labels: ['North', 'South', 'West', 'East'],
        series: [{ name: 'Measured', values: [-5, 1, 0, null], color: '#00756B' }], format: '0',
    });
    const graphic = body.querySelector('svg');
    assert.match(graphic.getAttribute('aria-label'), /Pie chart.*Includes saved chart data/);
    const [north, south] = graphic.querySelectorAll('path');
    assert.equal(graphic.querySelectorAll('path').length, 2);
    assert.match(north.getAttribute('d'), / 0 1 1 /);
    assert.match(south.getAttribute('d'), / 0 0 1 /);
    assert.equal(north.textContent, 'North: -5');
    assert.match(graphic.querySelector('desc').textContent, /absolute values.*North: -5; South: 1; West: 0/);
    assert.ok([...graphic.querySelectorAll('text')].some(text => text.textContent === 'Slice sizes use absolute values'));
    assert.deepEqual([...graphic.querySelectorAll('rect')].map(rect => rect.getAttribute('fill')),
        [north.getAttribute('fill'), south.getAttribute('fill')]);
    assert.match(graphic.textContent, /NorthSouthIncludes saved chart data$/);
});

test('pie draws one value as a circle and shows a message if the values are zero or missing', t => {
    const single = render(t, {
        ...chart, kind: 'pie', series: [{ name: 'Measured', values: [0, -4, null] }], legend: false
    });
    assert.equal(single.querySelector('circle title').textContent, 'Jun: -400%');
    assert.equal(single.querySelectorAll('rect').length, 0);

    const empty = render(t, { ...chart, kind: 'pie', series: [{ name: 'Measured', values: [0, null, 0] }] });
    assert.equal(empty.querySelector('circle, path'), null);
    assert.match(empty.textContent, /No nonzero values/);
});

test('charts outside the grid do not create an overlay', t => {
    const body = render(t, chart, [60, 120]);
    assert.equal(body.childElementCount, 0);
});
