import {
    chartDecimalSeparator, chartNumberFormat, chartPointText, chartValue, editableChartSeries, parseChartPoint,
} from './chart-data.js';
import { byId, canvas, chartDialog, chartField, seriesFields } from './dom.js';
import { chartDraftDirty, seriesChanges } from './drafts.js';
import { mayAuthor } from './guards.js';
import { historyShape } from './identity.js';
import { drafts, model } from './state.js';
import { updateDraftWarning } from './status.js';

export function createChartEditor({ runEdit }) {
    const chartTable = byId('chart-values');
    const seriesEditor = byId('chart-series-editor');
    const chartApply = byId('chart-point-apply');
    const chartCancel = byId('chart-point-cancel');
    const chartClose = byId('chart-close');

    function showChartData(shape, trigger) {
        drafts.chartView = { shape, slide: model.deck.slides[model.index], trigger, number: model.index };
        drafts.chart = undefined;
        updateChartEditor();
        chartMessage('');
        renderChartData();
        openChartPanel();
        chartClose.focus();
    }

    function openChartPanel() {
        const title = drafts.chartView?.shape?.chart?.title || 'Chart data';
        window.CellBridgePanel.open(chartDialog, drafts.chartView.trigger ?? canvas, {
            docked: true,
            id: 'slides-chart-data',
            title,
            side: 'right',
            keepOpen: () => drafts.chart?.saving || chartDraftDirty(),
        });
    }

    function currentChart() {
        return drafts.chartView?.slide === model.deck.slides[model.index] && drafts.chartView.slide.shapes.includes(drafts.chartView.shape);
    }

    function renderChartData() {
        const { shape, slide } = drafts.chartView;
        const { chart } = shape;
        const ids = mayAuthor() && editableChartSeries(shape);
        const slideId = slide.slideId;
        const canChange = ids && Number.isSafeInteger(slideId) && slideId > 0;
        let editable = false, editableLabels = false, editableStyles = false;
        const target = { slideId, shape: shape.id, groupPath: shape.groupPath };
        byId('chart-heading').textContent = chart.title || 'Chart data';
        drafts.chartView.editors = new Map();
        chartTable.replaceChildren();
        const header = chartTable.createTHead().insertRow();
        addHeading(header, 'col', 'Category');
        chart.series.forEach((series, i) => {
            const heading = addHeading(header, 'col', series.name, ids?.[i]);
            if (!mayAuthor() || !shape.chartSeriesEdits) return;
            const address = { ...target, edit: 'chartSeries', series: i };
            const expected = chartValue(model.deck.slides, address);
            if (!expected) return;
            editableStyles = true;
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'chart-series-edit';
            button.textContent = 'Style';
            button.setAttribute('aria-label', 'Edit series style, ' + series.name);
            button.style.setProperty('--series-color', window.CellBridgeWorkbookCharts.seriesColor(series, i));
            bindEditor(button, address, () => {
                drafts.chart = { address, expected, button };
                byId('chart-series-name').textContent = series.name;
                for (const [key, field] of Object.entries(seriesFields)) {
                    field.parentElement.hidden = !(key in expected);
                    if (key === 'color') field.value = expected.color ?? '#000000';
                    else field.checked = expected[key] ?? false;
                }
                chartMessage('');
                updateChartEditor();
                seriesEditor.querySelector('input:enabled').focus();
            });
            heading.append(button);
        });
        const body = chartTable.createTBody();
        chart.labels.forEach((category, point) => {
            const row = body.insertRow();
            addHeading(row, 'row', category, shape.chartLabelEdits?.categorySeries, point);
            chart.series.forEach((series, seriesIndex) => {
                const value = series.values[point];
                const cell = row.insertCell();
                const formatted = value == null ? 'No value' :
                    window.CellBridgeWorkbookCharts.formatDataValue(value, chart.format, series.dataFormat);
                const nativeSeries = canChange ? ids[seriesIndex] : undefined;
                const address = { ...target, edit: 'chartPoint', series: nativeSeries, point };
                if (!canChange || !Number.isFinite(value) || chartValue(model.deck.slides, address) !== value) {
                    cell.textContent = formatted;
                    return;
                }
                editable = true;
                const format = chartNumberFormat.exec(series.dataFormat) ?? chartNumberFormat.exec(chart.format);
                const percent = format?.[2] === '%';
                const suffix = percent ? '%' : format?.[3] ?? '';
                const number = suffix ? formatted.slice(0, -suffix.length) : formatted;
                const exact = chartPointText(value, percent);
                const label = parseChartPoint(number, percent)?.value === value ? formatted :
                    exact.replace('.', chartDecimalSeparator) + suffix;
                addEditor(cell, address, series.name + ', ' + category, label, value, exact, percent);
            });
        });
        byId('chart-data-status').textContent = editable || editableLabels
            ? 'Select ' + (editable && editableLabels ? 'a value or label' : editable ? 'a value' : 'a label') +
                ' to edit. Enter or Tab saves.'
            : editableStyles ? 'Select Style to edit a series.' : 'Saved chart data. This chart is read-only.';

        function bindEditor(button, address, open) {
            // A successful save rebuilds the table. Follow the native address across that rebuild.
            button.dataset.chartKey = [address.edit, address.series, address.point].join('-');
            drafts.chartView.editors.set(button.dataset.chartKey, { button, open });
            button.addEventListener('click', () => {
                if (drafts.chart) {
                    if (drafts.chart.address.edit !== 'chartSeries') void applyChartEdit(button);
                } else if (mayAuthor() && currentChart()) open();
            });
        }

        function addHeading(row, scope, text, series, point) {
            const heading = document.createElement('th');
            heading.scope = scope;
            row.append(heading);
            const address = { ...target, edit: 'chartLabel', series, point };
            if (!canChange || series == null || chartValue(model.deck.slides, address) !== text) {
                heading.textContent = text;
                return heading;
            }
            editableLabels = true;
            addEditor(heading, address, scope === 'col' ? 'Series name' : 'Category label', text, text);
            return heading;
        }

        function addEditor(cell, address, title, display, expected, exact, percent) {
            const label = address.edit === 'chartLabel';
            const button = document.createElement('button');
            button.type = 'button';
            button.className = label ? 'chart-label-edit' : 'chart-point-edit';
            button.title = 'Edit ' + (label ? title.toLowerCase() : title);
            button.setAttribute('aria-label', button.title + ', ' + display);
            button.textContent = display;
            const slot = document.createElement('span');
            slot.className = 'chart-cell';
            slot.append(button);
            cell.append(slot);
            bindEditor(button, address, () => {
                drafts.chart = { address, expected, exact, percent, button };
                chartField.setAttribute('aria-label', title + (percent ? ' (percent)' : ''));
                chartField.removeAttribute('aria-invalid');
                chartField.inputMode = label ? 'text' : 'decimal';
                chartField.maxLength = label ? 120 : 64;
                chartField.spellcheck = label;
                chartField.value = label ? expected : exact.replace('.', chartDecimalSeparator);
                slot.append(chartField);
                slot.toggleAttribute('data-percent', Boolean(percent));
                chartMessage('');
                updateChartEditor();
                chartField.focus();
                chartField.select();
            });
        }
    }

    function chartMessage(text, error = false) {
        const status = byId('chart-point-status');
        status.toggleAttribute('data-error', error);
        status.textContent = text;
    }

    function updateChartEditor() {
        const style = drafts.chart?.address.edit === 'chartSeries';
        seriesEditor.hidden = !style;
        chartApply.hidden = !style;
        chartCancel.hidden = !drafts.chart;
        chartClose.hidden = Boolean(drafts.chart);
        chartApply.disabled = Boolean(drafts.chart && (drafts.chart.saving || !mayAuthor()));
        chartCancel.disabled = Boolean(drafts.chart?.saving);
        chartField.readOnly = Boolean(drafts.chart && (drafts.chart.saving || !mayAuthor()));
        for (const [key, field] of Object.entries(seriesFields))
            field.disabled = !style || !(key in drafts.chart.expected) || chartApply.disabled;
        for (const button of chartTable.querySelectorAll('button'))
            button.disabled = style || button === drafts.chart?.button || Boolean(drafts.chart && !drafts.chart.saving && !mayAuthor());
        updateDraftWarning();
    }

    function finishChartEdit(message = '', next = drafts.chart.button, refresh = false) {
        const { button } = drafts.chart;
        drafts.chart = undefined;
        chartField.remove();
        updateChartEditor();
        if (refresh || !mayAuthor()) renderChartData();
        chartMessage(message);
        if (!mayAuthor()) {
            chartClose.focus();
        } else if (next) {
            const editor = drafts.chartView.editors.get(next.dataset.chartKey);
            if (editor && next !== button) editor.open();
            else (editor?.button ?? (next.isConnected ? next : chartClose)).focus();
        }
    }

    async function applyChartEdit(next = drafts.chart?.button) {
        if (!drafts.chart || drafts.chart.composing) return;
        if (drafts.chart.saving) {
            // Focus can leave the field before the destination button receives its click.
            if (next !== drafts.chart.button) drafts.chart.next = next;
            return;
        }
        if (!mayAuthor()) return;
        if (!currentChart()) return chartMessage('Return to the original chart or cancel this edit.', true);
        const { address, expected, percent } = drafts.chart;
        const label = address.edit === 'chartLabel';
        const style = address.edit === 'chartSeries';
        const noun = style ? 'Style' : label ? 'Label' : 'Value';
        if (!chartDraftDirty()) {
            finishChartEdit(noun + ' unchanged.', next);
            return;
        }
        const { slideId, shape, series, point } = address;
        const changes = style ? seriesChanges() : {};
        if (!style) {
            const text = chartField.value;
            if (next !== drafts.chart.button && text === drafts.chart.submitted) {
                chartField.focus();
                return;
            }
            const parsed = !label && parseChartPoint(text, percent);
            if (label ? !text.trim() || text.length > 120 || /[\p{Cc}\u2028\u2029]/u.test(text) :
                !parsed || parsed.significantDigits > 15) {
                chartMessage(label ? 'Enter a single line of text up to 120 characters.' :
                    'Enter a number in range with up to 15 significant digits.', true);
                chartField.setAttribute('aria-invalid', 'true');
                chartField.focus();
                return;
            }
            Object.assign(changes, { point, expected }, label ? { text } : { value: parsed.value });
        }
        const draft = drafts.chart;
        draft.next = next;
        draft.saving = true;
        draft.submitted = style ? JSON.stringify(changes) : chartField.value;
        updateChartEditor();
        chartMessage('Saving ' + noun.toLowerCase() + '…');
        const saved = await runEdit({ kind: address.edit, shape, [address.edit]: { slideId, series, ...changes } });
        if (drafts.chart !== draft) return;
        if (!saved) {
            drafts.chart.saving = false;
            updateChartEditor();
            if (style && document.activeElement === document.body)
                (seriesEditor.querySelector('input:enabled') ?? chartCancel).focus();
            if (!style && (document.activeElement === document.body || chartTable.contains(document.activeElement)))
                chartField.focus();
            chartMessage(byId('notice').hidden ? 'The chart edit was not saved.' : byId('message').textContent, true);
            return;
        }
        const current = historyShape(model.deck.slides, address);
        drafts.chartView.shape = current.shape;
        drafts.chartView.slide = model.deck.slides[current.slide];
        drafts.chartView.trigger = canvas.children[drafts.chartView.slide.shapes.indexOf(current.shape)]?.querySelector('.slide-chart-data');
        openChartPanel();
        finishChartEdit(noun + ' saved.', draft.next, true);
    }

    chartField.addEventListener('keydown', event => {
        if (event.isComposing || drafts.chart?.composing || event.keyCode === 229 ||
            event.altKey || event.ctrlKey || event.metaKey || !['Enter', 'Tab'].includes(event.key)) return;
        if (!drafts.chart || chartField.readOnly && !drafts.chart.saving) return;
        event.preventDefault();
        if (drafts.chart.saving) return;
        if (event.key === 'Enter') {
            void applyChartEdit();
            return;
        }
        const cells = [...chartTable.querySelectorAll('.chart-label-edit, .chart-point-edit')];
        const next = cells[cells.indexOf(drafts.chart.button) + (event.shiftKey ? -1 : 1)];
        void applyChartEdit(next ?? (event.shiftKey ? chartTable.parentElement : chartClose));
    });
    chartField.addEventListener('compositionstart', () => { drafts.chart.composing = true; });
    chartField.addEventListener('compositionend', () => {
        const draft = drafts.chart;
        if (!draft) return;
        draft.composing = false;
        if (document.activeElement !== chartField) queueMicrotask(() => {
            if (drafts.chart === draft) void applyChartEdit(null);
        });
    });
    chartField.addEventListener('blur', event => {
        const target = event.relatedTarget;
        if (!chartDialog.open || !drafts.chart || target === chartCancel ||
            target?.closest?.('[aria-controls="editor-recovery"], #editor-recovery')) return;
        void applyChartEdit(target?.closest?.('#chart-values button') ?? null);
    });
    chartDialog.addEventListener('mousedown', event => {
        // Keep focus until the click, including in browsers that don't focus buttons on press.
        if (document.activeElement === chartField &&
            event.target.closest('#chart-values button, #chart-point-cancel, [aria-controls="editor-recovery"]'))
            event.preventDefault();
    });
    chartDialog.querySelector('form').addEventListener('submit', event => {
        event.preventDefault();
        if (drafts.chart) void applyChartEdit();
        else chartDialog.close();
    });
    chartDialog.querySelector('form').addEventListener('input', () => {
        chartField.removeAttribute('aria-invalid');
        if (drafts.chart?.percent)
            chartField.parentElement.toggleAttribute('data-percent', !chartField.value.trimEnd().endsWith('%'));
        updateDraftWarning();
        if (!drafts.chart?.saving && mayAuthor()) chartMessage('');
    });
    chartClose.addEventListener('click', () => chartDialog.close());
    chartCancel.addEventListener('click', () => finishChartEdit());
    chartDialog.addEventListener('cancel', event => {
        if (!drafts.chart || window.CellBridgePanel.redirected(chartDialog)) return;
        event.preventDefault();
        if (!drafts.chart.saving) finishChartEdit();
    });
    chartDialog.addEventListener('close', () => {
        if (chartDialog.open) return;
        if (!window.CellBridgePanel.redirected(chartDialog)) drafts.chartView?.trigger?.focus({ preventScroll: true });
        drafts.chartView = drafts.chart = undefined;
        chartField.remove();
        updateDraftWarning();
    });

    return { showChartData, updateChartEditor };
}
