(() => {
    'use strict';

    const svgNamespace = 'http://www.w3.org/2000/svg';
    const palette = ['#156b60', '#934c38', '#426b9f', '#805a9c', '#975f1d', '#52772d'];
    const savedData = 'Includes saved chart data';
    const numericLabel = new Intl.NumberFormat(undefined, { maximumSignificantDigits: 4, useGrouping: false });
    const chartTypes = new Map([
        ['line', 'Line chart'], ['bar', 'Horizontal bar chart'], ['column', 'Column chart'], ['pie', 'Pie chart']
    ]);

    function svg(parent, name, attributes, content) {
        const node = document.createElementNS(svgNamespace, name);
        for (const [attribute, value] of Object.entries(attributes))
            node.setAttribute(attribute, value);
        if (content !== undefined)
            node.textContent = content;
        parent.append(node);
        return node;
    }

    function color(value, fallback) {
        return typeof value === 'string' && /^#[\da-f]{6}$/i.test(value) ? value : fallback;
    }

    function label(value, format) {
        const simple = /^(0(?:\.(0{1,4}))?)(%|"([^"]{1,12})")?$/.exec(format ?? '');
        if (!simple)
            return Math.abs(value) >= 1e9 || value !== 0 && Math.abs(value) < 1e-4
                ? value.toExponential(2) : numericLabel.format(value);
        const decimals = simple[2]?.length ?? 0;
        const scaled = simple[3] === '%' ? value * 100 : value;
        const suffix = simple[3] === '%' ? '%' : simple[4] ?? '';
        if (Math.abs(scaled) >= 1e9)
            return scaled.toExponential(2) + suffix;
        return scaled.toLocaleString(undefined, {
            minimumFractionDigits: decimals,
            maximumFractionDigits: decimals,
            useGrouping: false
        }) + suffix;
    }

    function axis(chart, width) {
        const values = chart.series.flatMap(series => series.values.filter(Number.isFinite));
        const dataMin = Math.min(0, ...values);
        const dataMax = Math.max(0, ...values);
        const minimum = Number.isFinite(chart.minimum) ? chart.minimum : dataMin;
        const maximum = Number.isFinite(chart.maximum) ? chart.maximum : dataMax;
        const lo = minimum < maximum ? minimum : dataMin;
        const hi = minimum < maximum ? maximum : dataMax || 1;
        const rawStep = Math.max((hi - lo) / (width > 250 ? 8 : 4), 1e-100);
        const magnitude = 10 ** Math.floor(Math.log10(rawStep));
        const step = ([1, 2, 2.5, 5, 10].find(factor => factor * magnitude >= rawStep) ?? 10) * magnitude;
        const min = chart.minimum === lo && minimum < maximum ? lo : Math.floor(lo / step) * step;
        const max = chart.maximum === hi && minimum < maximum ? hi : Math.ceil(hi / step) * step;
        const explicit = chart.majorUnit;
        const unit = explicit > 0 && (max - min) / explicit <= 16 ? explicit : step;
        const ticks = [];
        for (let index = 0; index <= 16; index++) {
            const tick = min + index * unit;
            if (tick > max + unit * 1e-8) break;
            ticks.push(Math.abs(tick) < unit * 1e-8 ? 0 : tick);
        }
        if (ticks.length === 1)
            ticks.push(max);
        return { min, max, ticks };
    }

    function text(parent, x, y, value, anchor = 'start', attributes = {}) {
        svg(parent, 'text', { x, y, 'text-anchor': anchor, ...attributes }, value);
    }

    function shortLabel(value, space) {
        const capacity = Math.max(1, Math.floor(space / 5.3));
        return value.length <= capacity ? value : value.slice(0, capacity - 1) + '…';
    }

    function seriesColor(series, index) {
        return color(series.color, palette[index % palette.length]);
    }

    function legend(svgRoot, chart, width, y) {
        const entryWidth = (width - 20) / chart.series.length;
        const entries = chart.series.map(series => shortLabel(series.name, entryWidth - 26));
        const widths = entries.map(name => Math.min(entryWidth, name.length * 5.3 + 26));
        let x = (width - widths.reduce((total, entry) => total + entry, 0) + 10) / 2;
        chart.series.forEach((series, index) => {
            const stroke = seriesColor(series, index);
            if (chart.kind === 'line') {
                svg(svgRoot, 'line', {
                    x1: x, x2: x + 12, y1: y - 3, y2: y - 3, stroke,
                    'stroke-width': 2, 'stroke-dasharray': series.dashed ? '5 3' : 'none'
                });
                if (series.markers)
                    svg(svgRoot, 'circle', { cx: x + 6, cy: y - 3, r: 2.5, fill: stroke });
            } else {
                svg(svgRoot, 'rect', { x, y: y - 9, width: 10, height: 8, fill: stroke });
            }
            text(svgRoot, x + 16, y, entries[index]);
            x += widths[index];
        });
    }

    function drawLine(svgRoot, chart, area, scale) {
        const { left, right, top, bottom } = area;
        const count = chart.labels.length;
        const step = (right - left) / Math.max(1, count - 1);
        const x = index => count === 1 ? (left + right) / 2 : left + step * (chart.reverseCategories ? count - 1 - index : index);
        const y = value => bottom - scale(value) * (bottom - top);
        const labelStep = Math.max(1, Math.ceil(38 / step));
        chart.labels.forEach((category, index) => {
            if (index % labelStep === 0)
                text(svgRoot, x(index), bottom + 14, shortLabel(category, Math.min(90, step * labelStep)), 'middle');
        });
        chart.series.forEach((series, index) => {
            let path = '';
            let connects = false;
            const stroke = seriesColor(series, index);
            series.values.forEach((value, point) => {
                if (Number.isFinite(value)) {
                    path += (connects ? 'L' : 'M') + x(point) + ' ' + y(value);
                    connects = true;
                } else {
                    connects = false;
                }
            });
            svg(svgRoot, 'path', {
                d: path, fill: 'none', stroke, 'stroke-width': 2.2, 'stroke-linecap': 'round',
                'stroke-linejoin': 'round', 'stroke-dasharray': series.dashed ? '5 4' : 'none'
            });
            series.values.forEach((value, point) => {
                if (Number.isFinite(value) && (series.markers ||
                    !Number.isFinite(series.values[point - 1]) && !Number.isFinite(series.values[point + 1])))
                    svg(svgRoot, 'circle', { cx: x(point), cy: y(value), r: 3, fill: stroke });
            });
        });
    }

    function drawBars(svgRoot, chart, area, scale) {
        const { left, right, top, bottom } = area;
        const count = chart.labels.length;
        const row = (bottom - top) / count;
        const height = row * 0.7 / chart.series.length;
        const x = value => left + scale(value) * (right - left);
        const baseline = x(0);
        const labelStep = Math.max(1, Math.ceil(12 / row));
        chart.labels.forEach((category, index) => {
            const y = top + row * (chart.reverseCategories ? index : count - 1 - index);
            if (index % labelStep === 0)
                text(svgRoot, left - 6, y + row / 2, shortLabel(category, left - 10), 'end',
                    { 'dominant-baseline': 'middle' });
            chart.series.forEach((series, seriesIndex) => {
                const value = series.values[index];
                if (!Number.isFinite(value)) return;
                const end = x(value);
                svg(svgRoot, 'rect', {
                    x: Math.min(baseline, end), y: y + row * 0.15 + seriesIndex * height,
                    width: Math.abs(end - baseline), height, fill: seriesColor(series, seriesIndex)
                });
            });
        });
    }

    function drawColumns(svgRoot, chart, area, scale) {
        const { left, right, top, bottom } = area;
        const count = chart.labels.length;
        const groupWidth = (right - left) / count;
        const columnWidth = groupWidth * 0.7 / chart.series.length;
        const labelStep = Math.max(1, Math.ceil(38 / groupWidth));
        const y = value => bottom - scale(value) * (bottom - top);
        const baseline = y(0);
        const description = [];
        chart.labels.forEach((category, index) => {
            const x = left + groupWidth * (chart.reverseCategories ? count - 1 - index : index);
            if (index % labelStep === 0)
                text(svgRoot, x + groupWidth / 2, bottom + 14,
                    shortLabel(category, Math.min(90, groupWidth * labelStep)), 'middle');
            chart.series.forEach((series, seriesIndex) => {
                const value = series.values[index];
                if (!Number.isFinite(value)) return;
                const end = y(value);
                const bar = svg(svgRoot, 'rect', {
                    x: x + groupWidth * 0.15 + seriesIndex * columnWidth, y: Math.min(baseline, end),
                    width: columnWidth, height: Math.abs(end - baseline), fill: seriesColor(series, seriesIndex)
                });
                const pointLabel = series.name + ', ' + category + ': ' + label(value, chart.format);
                svg(bar, 'title', {}, pointLabel);
                description.push(pointLabel);
            });
        });
        svg(svgRoot, 'desc', {}, description.join('; '));
    }

    function pieColor(series, index) {
        if (index === 0) return seriesColor(series, 0);
        return palette[index] ?? 'hsl(' + (index * 137.5 % 360) + ' 54% 37%)';
    }

    function drawPie(svgRoot, chart, width, height, top) {
        const series = chart.series[0];
        const entries = chart.labels.flatMap((name, index) => {
            const value = series.values[index];
            return Number.isFinite(value) ? [{ name, value, fill: pieColor(series, index) }] : [];
        });
        const slices = entries.filter(entry => entry.value !== 0);
        if (!slices.length) {
            svg(svgRoot, 'desc', {}, 'No nonzero values');
            text(svgRoot, width / 2, (top + height - 19) / 2, 'No nonzero values', 'middle');
            return;
        }

        const hasNegative = slices.some(entry => entry.value < 0);
        const note = 'Slice sizes use absolute values';
        const perRow = Math.max(2, Math.floor((width - 20) / 78));
        const legendRows = chart.legend ? Math.min(Math.floor(height / 100), 3, Math.ceil(slices.length / perRow)) : 0;
        const bottom = height - 18 - 14 * legendRows - (hasNegative ? 12 : 0);
        const cx = width / 2;
        const cy = (top + bottom) / 2;
        const radius = Math.min(width - 20, bottom - top) / 2;
        const max = Math.max(...slices.map(entry => Math.abs(entry.value)));
        const total = slices.reduce((sum, entry) => sum + Math.abs(entry.value) / max, 0);
        const fullTurn = 2 * Math.PI;
        let fraction = 0;
        const point = angle => (cx + radius * Math.sin(angle)) + ' ' + (cy - radius * Math.cos(angle));

        svg(svgRoot, 'desc', {}, (hasNegative ? note + '. ' : '') + entries.map(({ name, value }) =>
            name + ': ' + label(value, chart.format)).join('; '));
        for (const { name, value, fill } of slices) {
            const part = Math.abs(value) / max / total;
            const next = fraction + part;
            if (next === fraction) continue;
            const slice = part === 1
                ? svg(svgRoot, 'circle', { cx, cy, r: radius, fill })
                : svg(svgRoot, 'path', {
                    d: 'M' + cx + ' ' + cy + 'L' + point(fraction * fullTurn) + 'A' + radius + ' ' + radius +
                        ' 0 ' + (part > 0.5 ? 1 : 0) + ' 1 ' + point(next * fullTurn) + 'Z', fill
                });
            svg(slice, 'title', {}, name + ': ' + label(value, chart.format));
            fraction = next;
        }

        if (hasNegative)
            text(svgRoot, width / 2, height - 16, note, 'middle', { 'font-size': 8 });
        const slots = legendRows * perRow;
        if (!slots) return;
        const entryWidth = (width - 20) / perRow;
        const visible = slices.length <= slots ? slices : [
            ...slices.slice(0, slots - 1), { name: '+' + (slices.length - slots + 1) + ' more' }
        ];
        visible.forEach(({ name, fill }, index) => {
            const x = 10 + (index % perRow) * entryWidth;
            const y = bottom + 12 + Math.floor(index / perRow) * 14;
            if (fill) svg(svgRoot, 'rect', { x, y: y - 8, width: 8, height: 8, fill });
            text(svgRoot, x + (fill ? 12 : 0), y, shortLabel(name, entryWidth - (fill ? 16 : 4)));
        });
    }

    function chartGraphic(container, chart, width, height, stale) {
        const isBar = chart.kind === 'bar';
        const chartName = chart.title || chart.series.map(series => series.name).join(', ');
        const type = chartTypes.get(chart.kind);
        const status = stale
            ? chart.usesSavedData ? 'Saved data. Update pending' : 'Chart update pending'
            : chart.usesSavedData ? savedData : '';
        const graphic = svg(container, 'svg', {
            width: '100%', height: '100%', viewBox: '0 0 ' + width + ' ' + height, role: 'img',
            'aria-label': [chartName, type, status].filter(Boolean).join('. ') + '.',
            fill: color(chart.textColor, '#475b59'), 'font-family': 'system-ui, sans-serif', 'font-size': 10
        });

        const top = chart.title ? 25 : 14;
        if (chart.title)
            text(graphic, width / 2, 16, shortLabel(chart.title, width - 20), 'middle', { 'font-weight': 600 });
        if (chart.kind === 'pie') {
            drawPie(graphic, chart, width, height, top);
        } else {
            drawCartesian(graphic, chart, width, height, top, isBar);
        }
        if (status)
            text(graphic, width - 7, height - 5, status, 'end', { 'font-size': 9 });
    }

    function drawCartesian(graphic, chart, width, height, top, isBar) {
        const { min, max, ticks } = axis(chart, width);
        const format = value => label(value, chart.format);
        const labelWidth = Math.max(...(isBar ? chart.labels : ticks.map(format)).map(value => value.length)) * 5.7;
        const left = Math.min(width * 0.38, Math.max(30, labelWidth + 12));
        const right = width - (isBar ? 25 : 24);
        const bottom = height - (chart.legend ? 51 : 34);
        const range = value => Math.max(0, Math.min(1, (value - min) / (max - min)));
        const gridColor = color(chart.gridline, '#e3ece8');
        const axisColor = color(chart.border, '#c5d5cf');

        for (const tick of ticks) {
            if (isBar) {
                const x = left + range(tick) * (right - left);
                svg(graphic, 'line', { x1: x, y1: top, x2: x, y2: bottom, stroke: gridColor });
                text(graphic, x, bottom + 14, format(tick), 'middle');
            } else {
                const y = bottom - range(tick) * (bottom - top);
                svg(graphic, 'line', { x1: left, y1: y, x2: right, y2: y, stroke: gridColor });
                text(graphic, left - 5, y + 3, format(tick), 'end');
            }
        }
        svg(graphic, 'path', {
            d: 'M' + left + ' ' + top + 'V' + bottom + 'H' + right, fill: 'none', stroke: axisColor
        });
        if (chart.kind === 'column' && min < 0 && max > 0) {
            const zero = bottom - range(0) * (bottom - top);
            svg(graphic, 'line', { x1: left, y1: zero, x2: right, y2: zero, stroke: axisColor });
        }

        const area = { left, right, top, bottom };
        if (isBar)
            drawBars(graphic, chart, area, range);
        else if (chart.kind === 'column')
            drawColumns(graphic, chart, area, range);
        else
            drawLine(graphic, chart, area, range);
        if (chart.legend)
            legend(graphic, chart, width, height - 19);
    }

    function position(marker, columnOffsets, rowOffsets, scale) {
        return {
            x: columnOffsets[marker.column] + marker.x * scale,
            y: rowOffsets[marker.row] + marker.y * scale
        };
    }

    function render(charts, columnOffsets, rowOffsets, zoom, { stale = false } = {}) {
        const fragment = document.createDocumentFragment();
        const scale = zoom / 100;
        if (!(scale > 0 && Number.isFinite(scale))) return fragment;

        for (const chart of charts ?? []) {
            if (!chartTypes.has(chart?.kind) || !chart.series?.length || !chart.labels?.length) continue;
            const start = position(chart.start, columnOffsets, rowOffsets, scale);
            const end = position(chart.end, columnOffsets, rowOffsets, scale);
            const width = (end.x - start.x) / scale;
            const height = (end.y - start.y) / scale;
            if (!(width >= 132 && height >= 100 && Number.isFinite(width) && Number.isFinite(height)))
                continue;

            const element = document.createElement('div');
            element.className = 'workbook-chart';
            Object.assign(element.style, {
                position: 'absolute', pointerEvents: 'none', overflow: 'hidden', boxSizing: 'border-box',
                left: start.x + 'px', top: start.y + 'px', width: end.x - start.x + 'px', height: end.y - start.y + 'px',
                background: color(chart.background, '#ffffff'), border: '1px solid ' + color(chart.border, '#c5d5cf')
            });
            chartGraphic(element, chart, width, height, stale);
            fragment.append(element);
        }
        return fragment;
    }

    window.CellBridgeWorkbookCharts = { render };
})();
