import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { JSDOM } from 'jsdom';
import { assertNoNode, closeAfterTest } from './test-assets.mjs';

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
    closeAfterTest(t, window);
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
    const markers = graphic.querySelectorAll('circle[r="3"]');
    assert.equal(markers.length, 2);
    const axis = graphic.querySelector('svg > line');
    assert.equal(markers[0].getAttribute('cx'), axis.getAttribute('x1'));
    assert.equal(markers[1].getAttribute('cx'), axis.getAttribute('x2'));
    assert.match(graphic.textContent, /May.*Jun.*Jul.*Measured.*Includes saved chart data/);
    assertNoNode(graphic.querySelector('.chart-value-label'));
});

test('line chart insets categories and labels only the requested series below its markers', t => {
    const values = [0.934, 0.945, 0.951, 0.898, 0.924, 0.956];
    const body = render(t, {
        ...chart, categoriesBetweenTicks: true, reverseCategories: true, background: '#F6F7F1',
        labels: ['Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep'],
        series: [
            { name: 'Target', values: values.map(() => 0.96), dashed: true },
            { name: 'Actual', values, markers: true, valueLabels: { position: 'b', format: '0.0%' } }
        ],
        minimum: 0.86, maximum: 1, majorUnit: 0.02
    }, [60, 120, 800]);
    const axis = body.querySelector('svg > line');
    const left = Number(axis.getAttribute('x1'));
    const right = Number(axis.getAttribute('x2'));
    const halfInterval = (right - left) / 12;
    const markers = [...body.querySelectorAll('circle[r="3"]')];
    const labels = [...body.querySelectorAll('.chart-value-label')];
    assert.deepEqual(labels.map(label => label.textContent), ['93.4%', '94.5%', '95.1%', '89.8%', '92.4%', '95.6%']);
    assert.ok(Math.abs(Number(markers[0].getAttribute('cx')) - (right - halfInterval)) < 1e-9);
    assert.ok(Math.abs(Number(markers.at(-1).getAttribute('cx')) - (left + halfInterval)) < 1e-9);
    labels.forEach((label, index) => {
        const marker = markers[index];
        assert.equal(label.getAttribute('x'), marker.getAttribute('cx'));
        assert.ok(Number(label.getAttribute('y')) > Number(marker.getAttribute('cy')));
        assert.equal(label.getAttribute('paint-order'), 'stroke fill');
        assert.equal(label.getAttribute('stroke'), '#F6F7F1');
    });
});

test('malformed value label metadata leaves the line and markers visible', t => {
    const body = render(t, {
        ...chart, series: [{ ...chart.series[0], valueLabels: { position: 't', excludedPoints: 1 } }]
    });
    assert.ok(body.querySelector('path[stroke="#00756B"]'));
    assert.equal(body.querySelectorAll('circle[r="3"]').length, 2);
    assertNoNode(body.querySelector('.chart-value-label'));
});

test('line labels skip point overrides, marker collisions and positions outside the plot', t => {
    const body = render(t, {
        ...chart, legend: false, categoriesBetweenTicks: true,
        labels: ['Apr', 'May', 'Jun', 'Jul', 'Aug'],
        series: [
            { name: 'Observed', values: [0.5, 0.6, 0.7, 0, null], markers: true,
                valueLabels: { position: 'b', format: '0.0%', excludedPoints: [1] } },
            { name: 'Other', values: [null, null, 0.66, null, null], markers: true }
        ]
    });
    assert.deepEqual([...body.querySelectorAll('.chart-value-label')].map(label => label.textContent), ['50.0%']);
});

test('crowded plots omit overlapping value labels', t => {
    const values = Array(40).fill(0.5);
    const body = render(t, {
        ...chart, title: null, legend: false, categoriesBetweenTicks: true,
        labels: values.map((_, index) => String(index)),
        series: [{ name: 'Observed', values, valueLabels: { position: 't', format: '0.0%' } }]
    }, [60, 120, 326]);
    const positions = [...body.querySelectorAll('.chart-value-label')].map(label => Number(label.getAttribute('x')));
    assert.ok(positions.length > 1 && positions.length < values.length);
    assert.ok(positions.slice(1).every((x, index) => x - positions[index] >= (5 * 9 + 2)));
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
        ...chart, kind: 'column', usesSavedData: false, reverseCategories: true, labels: ['East', 'Direct-to-consumer'],
        series: [
            { name: 'Measured', values: [0.5, null], color: '#00756B', dataFormat: '0.0%' },
            { name: 'Target', values: [-0.5, 0.75], color: '#934C38', dataFormat: '0.00000%' }
        ],
        minimum: -1
    });
    const graphic = body.querySelector('svg');
    assert.equal(graphic.getAttribute('aria-label'), 'Saved results. Column chart.');
    const [positive, negative, direct] = [...graphic.querySelectorAll('rect > title')].map(title => title.parentElement);
    const position = (element, axis) => Number(element.getAttribute(axis));
    assert.equal(position(positive, 'y') + position(positive, 'height'), position(negative, 'y'));
    assert.ok(position(direct, 'x') < position(positive, 'x'));
    assert.ok([...graphic.querySelectorAll('text')].some(text => text.textContent === 'Direct-to-consumer'));
    assert.ok(position(positive, 'x') < position(negative, 'x'));
    assert.equal(positive.textContent, 'Measured, East: 50.0%');
    assert.equal(negative.textContent, 'Target, East: -50%');
    assert.match(graphic.querySelector('desc').textContent, /Measured, East: 50\.0%; Target, East: -50%/);
    assert.ok([...graphic.querySelectorAll('text')].some(text => text.textContent === '50%'));
    assert.match(graphic.textContent, /MeasuredTarget$/);
});

test('column value labels use their own number format and sit beyond signed ends', t => {
    const body = render(t, {
        ...chart, kind: 'column', usesSavedData: false, legend: false, labels: ['East', 'West'],
        series: [{
            name: 'Measured', values: [0.5, -0.5], dataFormat: '0.0%',
            valueLabels: { position: 'outEnd', format: '0.0' }
        }],
        minimum: -1
    });
    const [positive, negative] = [...body.querySelectorAll('rect > title')].map(title => title.parentElement);
    const [above, below] = body.querySelectorAll('.chart-value-label');
    const position = (element, axis) => Number(element.getAttribute(axis));
    assert.equal(positive.textContent, 'Measured, East: 50.0%');
    assert.equal(above.textContent, '0.5');
    assert.equal(below.textContent, '-0.5');
    assert.ok(position(above, 'y') < position(positive, 'y'));
    assert.ok(position(below, 'y') > position(negative, 'y') + position(negative, 'height'));
});

test('pie uses category swatches and absolute slice sizes while retaining signed values', t => {
    const body = render(t, {
        ...chart, kind: 'pie', labels: ['North', 'South', 'West', 'East'],
        series: [{ name: 'Measured', values: [-5, 1, 0, null], color: '#00756B', dataFormat: '0.0' }], format: '0',
    });
    const graphic = body.querySelector('svg');
    assert.match(graphic.getAttribute('aria-label'), /Pie chart.*Includes saved chart data/);
    const [north, south] = graphic.querySelectorAll('path');
    assert.equal(graphic.querySelectorAll('path').length, 2);
    assert.match(north.getAttribute('d'), / 0 1 1 /);
    assert.match(south.getAttribute('d'), / 0 0 1 /);
    assert.equal(north.textContent, 'North: -5.0');
    assert.match(graphic.querySelector('desc').textContent, /absolute values.*North: -5\.0; South: 1\.0; West: 0\.0/);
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
    assertNoNode(empty.querySelector('circle, path'));
    assert.match(empty.textContent, /No nonzero values/);
});

test('charts outside the grid do not create an overlay', t => {
    const body = render(t, chart, [60, 120]);
    assert.equal(body.childElementCount, 0);
});
