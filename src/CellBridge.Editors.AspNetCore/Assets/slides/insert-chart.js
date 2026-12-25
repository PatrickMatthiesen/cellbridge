import { parseChartPoint } from './chart-data.js';
import { byId } from './dom.js';
import { changedDialogFields } from './drafts.js';
import { canOpenSlidePanel } from './guards.js';
import { bindToolbarMenuTrigger } from './menus.js';
import { drafts } from './state.js';

function validLabel(text) {
    return text.trim() && text.length <= 120 && !/[\p{Cc}\p{Cs}\u2028\u2029\ufffe\uffff]|_x[\da-f]{4}_/iu.test(text);
}

const labelHint = 'Use 1 to 120 characters on one line, without controls or Excel escape codes.';

function chartData([header, ...rows]) {
    const series = header.slice(1).map(name => ({ name, values: [] }));
    const invalid = series.findIndex(item => !validLabel(item.name));
    if (invalid >= 0) return 'Name series ' + (invalid + 1) + '. ' + labelHint;
    const categories = [];
    for (const [index, [category, ...values]] of rows.entries()) {
        if (!validLabel(category)) return 'Name category ' + (index + 1) + '. ' + labelHint;
        categories.push(category);
        for (const [column, text] of values.entries()) {
            const point = parseChartPoint(text, false);
            if (!point || point.significantDigits > 15)
                return `Category ${index + 1}, series ${column + 1} needs a number with up to 15 significant digits. ` +
                    'Use zero or a magnitude from 2.2250738585072014e-308 to 1e100.';
            series[column].values.push(point.value);
        }
    }
    return { categories, series };
}

export function bindChartInsertion(dialogs) {
    const button = byId('insert-chart');
    const dialog = byId('insert-chart-dialog');
    const form = dialog.querySelector('form');
    const types = form.elements.namedItem('chart-type');
    const title = byId('insert-chart-title');
    const categories = byId('insert-chart-categories');
    const series = byId('insert-chart-series');
    const grid = byId('insert-chart-grid');
    const snapshot = byId('insert-chart-data');
    const undoPaste = byId('insert-chart-undo-paste');
    let data, previousSeries, beforePaste;

    function validSize() {
        return [categories, series].every(field => Number.isInteger(field.valueAsNumber) &&
            field.valueAsNumber >= 1 && field.valueAsNumber <= Number(field.max)) &&
            (types.value !== 'pie' || series.valueAsNumber === 1);
    }

    function getEdit() {
        const slideId = drafts.authoring.slide.slideId;
        if (!Number.isSafeInteger(slideId) || slideId <= 0) return 'Choose a slide with a saved slide ID.';
        if (!validLabel(title.value)) return 'Enter a chart title. ' + labelHint;
        if (!validSize()) return 'Use 1–50 categories and 1–6 series. Pie charts use one series.';
        // Keep cells outside the selected dimensions so a smaller range or a pie preview is reversible.
        const values = chartData(data.slice(0, categories.valueAsNumber + 1).map(row => row.slice(0, series.valueAsNumber + 1)));
        return typeof values === 'string' ? values :
            { kind: 'insertChart', slideId, chart: { type: types.value, title: title.value, ...values } };
    }

    function render() {
        if (!validSize()) return;
        grid.replaceChildren();
        const head = grid.createTHead(), body = grid.createTBody();
        for (let r = 0; r <= categories.valueAsNumber; r++) {
            const row = (r ? body : head).insertRow();
            data[r] ??= [];
            for (let c = 0; c <= series.valueAsNumber; c++) {
                const cell = document.createElement(r && c ? 'td' : 'th');
                row.append(cell);
                if (!r && !c) {
                    cell.textContent = 'Category';
                    continue;
                }
                const field = document.createElement('input');
                const label = !r ? 'Series ' + c : !c ? 'Category ' + r : `Category ${r}, series ${c}`;
                field.setAttribute('aria-label', label);
                if (r && c) field.inputMode = 'decimal';
                field.value = data[r][c] ??= r && c ? '' : label;
                cell.append(field);
            }
        }
    }

    // One labeled field lets the shared draft and recovery code track this variable-size grid.
    function remember() {
        data[0][0] = types.value;
        snapshot.value = data.map(row => row.join('\t')).join('\n');
    }

    function update(event) {
        const field = event.target;
        if (field !== title) undoPaste.hidden = true;
        if (grid.contains(field)) {
            const cell = field.parentElement;
            data[cell.parentElement.rowIndex][cell.cellIndex] = field.value;
        } else if (field.name === 'chart-type') {
            const pie = types.value === 'pie';
            if (pie !== series.disabled) {
                if (pie) previousSeries = series.value;
                series.value = pie ? '1' : previousSeries;
                series.disabled = pie;
                render();
            }
        } else if ((field === categories || field === series) &&
            (grid.rows.length !== categories.valueAsNumber + 1 || grid.rows[0].cells.length !== series.valueAsNumber + 1)) render();
        message.textContent = '';
        remember();
    }
    for (const type of ['input', 'change']) form.addEventListener(type, update);

    const open = dialogs.bindAuthoringDialog(dialog, getEdit, [title, categories, series, snapshot]);
    const message = dialog.querySelector('.dialog-error');
    grid.addEventListener('keydown', event => {
        if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey ||
            !['Enter', 'ArrowUp', 'ArrowDown'].includes(event.key)) return;
        event.preventDefault();
        const cell = event.target.parentElement;
        const step = event.key === 'ArrowUp' || event.key === 'Enter' && event.shiftKey ? -1 : 1;
        const next = grid.rows[cell.parentElement.rowIndex + step]?.cells[cell.cellIndex].querySelector('input');
        if (next) {
            next.focus();
            next.select();
        } else if (step > 0) form.querySelector('[value="apply"]').focus();
    });

    function replaceData(rows, height, width, multiSeries) {
        data = rows;
        categories.value = height;
        series.value = width;
        previousSeries = multiSeries;
        render();
        categories.dispatchEvent(new Event('input', { bubbles: true }));
        grid.querySelector('input').focus();
    }

    undoPaste.addEventListener('click', () => replaceData(...beforePaste));
    grid.addEventListener('paste', event => {
        const text = event.clipboardData?.getData('text/plain');
        if (!text || !/[\t\r\n]/.test(text)) return;
        event.preventDefault();
        if (grid.closest('fieldset').disabled) return;
        const rows = text.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n').map(line => line.split('\t'));
        const count = rows[0].length - 1;
        if (rows.length < 2 || rows.length > 51 || count < 1 || count > 6 ||
            rows.some(row => row.length !== count + 1)) {
            message.textContent = 'Paste a rectangular table with series names above 1–50 categories and 1–6 series.';
            return;
        }
        if (types.value === 'pie' && count !== 1) {
            message.textContent = 'Paste one series for a pie chart or choose another chart type.';
            return;
        }
        const result = chartData(rows);
        if (typeof result === 'string') {
            message.textContent = result;
            return;
        }
        beforePaste = [data, grid.rows.length - 1, grid.rows[0].cells.length - 1, previousSeries];
        replaceData(rows, rows.length - 1, count, count);
        undoPaste.hidden = false;
    });

    bindToolbarMenuTrigger(button, event => {
        if (button.disabled || event.defaultPrevented || !canOpenSlidePanel()) return;
        event.preventDefault();
        form.reset();
        undoPaste.hidden = true;
        series.disabled = false;
        data = [['', 'North', 'South'], ['Q1', '12', '9'], ['Q2', '18', '14'], ['Q3', '15', '17'], ['Q4', '24', '19']];
        render();
        remember();
        open(button);
        button.setAttribute('aria-expanded', String(dialog.open));
    });
    dialog.addEventListener('cancel', event => {
        const draft = drafts.authoring;
        if (draft?.dialog === dialog && !draft.saving && changedDialogFields(draft.initial)) {
            event.preventDefault();
            message.textContent = 'Choose Cancel to discard your chart draft.';
        }
    });
    dialog.addEventListener('close', () => {
        if (!dialog.open) button.setAttribute('aria-expanded', 'false');
    });
}
