const palette = ['#32779e', '#238475', '#a25538', '#865f9e', '#a77b29', '#496e58'];
const colorPattern = /^#[0-9a-f]{6}$/i;
const hiddenStyle = 'position:absolute;width:1px;height:1px;padding:0;margin:-1px;overflow:hidden;' +
    'clip-path:inset(50%);white-space:nowrap;border:0';
const axisFormat = new Intl.NumberFormat(undefined, { maximumSignificantDigits: 8 });
const compactAxisFormat = new Intl.NumberFormat(undefined, { notation: 'scientific', maximumSignificantDigits: 4 });

function formatTick(value) {
    const magnitude = Math.abs(value);
    return (magnitude >= 100000 || (magnitude > 0 && magnitude < 0.001) ? compactAxisFormat : axisFormat).format(value);
}

function chartScale(chart, series) {
    const values = series.flatMap(item => item.values).filter(Number.isFinite);
    const dataMin = Math.min(0, ...values);
    const dataMax = Math.max(0, ...values);
    let min = chart.min ?? dataMin;
    let max = chart.max ?? dataMax;
    if (max <= min) {
        const step = Math.abs(min || max) || 1;
        if (chart.min == null && chart.max != null) min = max - step;
        else max = min + step;
    }

    const span = max - min;
    const project = value => Math.max(0, Math.min(100, (value - min) / span * 100));
    const requestedUnit = chart.majorUnit;
    const tickCount = Math.floor(span / requestedUnit + 1e-10);
    const ticks = requestedUnit > 0 && tickCount >= 1 && tickCount <= 8
        ? Array.from({ length: tickCount + 1 }, (_, index) => min + index * requestedUnit)
        : Array.from({ length: 5 }, (_, index) => min + span * (index / 4));
    return { project, ticks };
}

function chartBars(series, index, category, horizontal, project) {
    const zero = project(0);
    return series.map(({ name, color, values }) => {
        const value = values[index];
        const envelope = 'position:relative;min-width:0;min-height:0';
        if (value == null) return ['div', { style: envelope }];
        const end = project(value);
        const offset = Math.min(zero, end);
        const length = Math.abs(end - zero);
        const dimensions = horizontal
            ? `left:${offset}%;width:${length}%;top:0;bottom:0`
            : `bottom:${offset}%;height:${length}%;left:0;right:0`;
        return ['div', { style: envelope }, ['div', {
            style: `position:absolute;${dimensions};background-color:${color}`,
            title: `${category} · ${name} · ${value}`,
        }]];
    });
}

function chartGrid(categories, series, horizontal, height, { project, ticks }) {
    const axis = horizontal ? 'rows' : 'columns';
    const labels = categories.map(category => ['div', {
        style: 'min-width:0;overflow:hidden;overflow-wrap:anywhere;line-height:1.15;' +
            (horizontal ? 'align-self:center;text-align:right;padding-inline-end:0.6em' : 'text-align:center;padding:0.25em'),
        title: category,
    }, category]);
    const lineStyle = horizontal
        ? 'top:0;bottom:0;border-left:1px solid'
        : 'left:0;right:0;border-top:1px solid';
    const tickLines = ticks.map(tick => ['div', {
        style: `position:absolute;${lineStyle} ${tick === 0 ? '#a4b3b8' : '#dce4e6'};` +
            `${horizontal ? 'left' : 'bottom'}:${project(tick)}%`,
    }]);
    const tickLabels = ticks.map(tick => ['span', {
        style: 'position:absolute;white-space:nowrap;' + (horizontal
            ? `left:${project(tick)}%;transform:translateX(-50%);top:0.25em`
            : `bottom:${project(tick)}%;transform:translateY(50%);right:0.6em`),
    }, formatTick(tick)]);
    const groups = categories.map((category, index) => ['div', {
        style: `display:grid;grid-template-${axis}:repeat(${series.length},minmax(0,1fr));gap:2px;` +
            (horizontal ? 'padding-block:5px' : 'padding-inline:10%'),
    }, ...chartBars(series, index, category, horizontal, project)]);
    const template = horizontal ? 'minmax(5em,25%) minmax(0,1fr)' : '4.5em minmax(0,1fr)';
    const track = `display:grid;grid-template-${axis}:repeat(${categories.length},minmax(0,1fr))`;

    return ['div', {
        'aria-hidden': 'true',
        style: `display:grid;grid-template-columns:${template};grid-template-rows:${height}px auto;` +
            `min-width:${horizontal ? 240 : Math.max(260, 74 + categories.length * 38)}px;padding-inline-end:1.5em`,
    }, ['div', {
        style: horizontal ? track : 'position:relative;grid-column:1;grid-row:1',
    }, ...(horizontal ? labels : tickLabels)],
    ['div', { style: `position:relative;${track}` }, ...tickLines, ...groups],
    ['div', {
        style: 'grid-column:2;min-height:1.4em;' + (horizontal ? 'position:relative' : track),
    }, ...(horizontal ? tickLabels : labels)]];
}

export function chartDOM(chart) {
    const horizontal = chart.direction === 'bar';
    const categories = chart.categories;
    const series = chart.series.map((item, index) => ({
        ...item, color: colorPattern.test(item.color) ? item.color : palette[index % palette.length],
    }));
    const align = chart.align === 'right' ? 'margin-inline-start:auto' :
        chart.align === 'center' ? 'margin-inline:auto' : 'margin-inline-end:auto';
    const height = Math.max(horizontal ? categories.length * Math.max(26, series.length * 5 + 10) : 120,
        Math.min(460, chart.height - 26 - (chart.title ? 25 : 0) - (chart.showLegend ? 22 : 0)));
    const legend = ['div', {
        'aria-hidden': 'true',
        style: 'display:flex;flex-wrap:wrap;justify-content:center;gap:0.3em 1em;margin-block-start:0.6em',
    }, ...series.map(({ name, color }) => ['span', {
        style: 'display:inline-flex;align-items:center;gap:0.35em;max-width:100%;overflow-wrap:anywhere',
    }, ['span', { style: `display:inline-block;width:0.85em;height:0.85em;flex:none;background-color:${color}` }], name])];
    const table = ['table', { style: hiddenStyle },
        ['caption', 'Chart data'],
        ['thead', ['tr', ['th', { scope: 'col' }, 'Category'],
            ...series.map(({ name }) => ['th', { scope: 'col' }, name])]],
        ['tbody', ...categories.map((category, index) => ['tr',
            ['th', { scope: 'row' }, category],
            ...series.map(({ values }) => ['td', values[index] == null ? '' : String(values[index])]),
        ])],
    ];

    return ['figure', {
        class: 'word-chart',
        'aria-label': chart.description || chart.title || 'Bar chart',
        style: `box-sizing:border-box;width:${chart.width}px;max-width:100%;${align};margin-block:0;` +
            'color:#35535f;background:white;padding:0.45em 0;overflow-x:auto;position:relative;' +
            'font:13px/1.3 system-ui,sans-serif;text-align:start',
    },
    ...(chart.title ? [['figcaption', {
        style: 'text-align:center;margin-block-end:0.45em;font-weight:600;overflow-wrap:anywhere',
    }, chart.title]] : []),
    chartGrid(categories, series, horizontal, height, chartScale(chart, series)),
    ...(chart.showLegend ? [legend] : []),
    table];
}
