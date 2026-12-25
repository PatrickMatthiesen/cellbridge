import { address, columnCount, parseAddress, rowCount } from './addresses.js';
import { occupiedChartRange } from './chart-model.js';
import { cellDisplay, displayedResult } from './display.js';
import { draftEntry, editChanged } from './draft.js';
import { conditionalRangeContains, entryAt, hasFormulaOutput, mergeAt, populatedPositions } from './entries.js';
import { borderProperties, formattedValue } from './format.js';
import { columnsAt100, rowsAt100 } from './geometry.js';
import { appearanceAt, applyBorders, applyTextFormat, paintRowLabels, tablePaintForRow, updateRenderedCell } from './paint.js';
import { cursor, edits, inputState, model } from './state.js';

const wholeSheet = { top: 0, left: 0, bottom: rowCount - 1, right: columnCount - 1 };
const cellLimit = 20000;
const pageLimit = 200;
const tooLarge = 'This range exceeds 20,000 cells or 200 pages. Select a smaller range to print.';

function visibleRows() {
    if (!cursor.filterView) return rowsAt100;
    let removed = 0;
    return rowsAt100.map((offset, index) => {
        if (cursor.filterView.hidden.has(index - 1)) removed += offset - rowsAt100[index - 1];
        return offset - removed;
    });
}

function* printCells(range) {
    // Browser menu printing can run before the focused input has blurred.
    const key = inputState.edit?.sheet === model.sheet.name && editChanged() ? inputState.edit.address : null;
    if (key) {
        const { row, column } = parseAddress(key);
        if (conditionalRangeContains(range, row, column)) yield { key, row, column, draft: draftEntry() };
    }
    for (const cell of populatedPositions(range)) if (cell.key !== key) yield cell;
}

// Measure wrapped labels at print size in one layout pass. Grow the print
// rows before placing charts and page breaks, leaving the worksheet intact.
function fitWrappedRows(target, items, rows) {
    const wrapped = items.filter(item => item.format.wrap);
    if (!wrapped.length) return rows;
    const probe = document.createElement('div');
    probe.className = 'axis-fit-row';
    for (const { key, row, column, draft, format, right, x } of wrapped) {
        const cell = document.createElement('div');
        cell.className = 'cell';
        cell.style.width = right - x + 'px';
        if (format.bold || tablePaintForRow(row)?.some(span => span.paint.color && column >= span.left && column <= span.right))
            cell.style.fontWeight = 'bold';
        if (format.italic) cell.style.fontStyle = 'italic';
        const label = document.createElement('span');
        label.className = 'cell-label';
        const appearance = appearanceAt(key, row, column);
        const display = draft ? { raw: draft.value, numeric: draft.numeric, format }
            : displayedResult(cellDisplay(model.sheet, key), key);
        label.textContent = formattedValue(display, model.sheet.date1904, appearance?.numberCode).text;
        applyTextFormat(cell, label, format, 100);
        applyBorders(cell, appearance);
        cell.append(label);
        probe.append(cell);
    }
    target.append(probe);
    const extra = new Map();
    for (const [index, cell] of probe.childNodes.entries()) {
        const { row, y, bottom } = wrapped[index];
        const needed = Math.ceil(cell.getBoundingClientRect().height) - (bottom - y);
        if (needed > (extra.get(row) ?? 0)) extra.set(row, needed);
    }
    probe.remove();
    if (!extra.size) return rows;
    let added = 0;
    const adjusted = rows.map((offset, index) => {
        added += extra.get(index - 1) ?? 0;
        return offset + added;
    });
    for (const item of items) {
        item.y = adjusted[item.row];
        item.bottom = adjusted[(item.merge?.bottom ?? item.row) + 1];
    }
    return adjusted;
}

function printItems(target, range) {
    const rows = visibleRows();
    const columns = columnsAt100;
    const items = [];
    for (const cell of printCells(range)) {
        const { row, column } = cell;
        const merge = mergeAt(cell);
        if (merge && (row !== merge.anchor.row || column !== merge.anchor.column)) continue;
        const x = columns[column];
        const y = rows[row];
        const right = columns[(merge?.right ?? column) + 1];
        const bottom = rows[(merge?.bottom ?? row) + 1];
        if (right <= x || bottom <= y) continue;
        const entry = entryAt(model.sheet, cell.key);
        const format = cell.draft?.format ?? entry.format;
        if (!(cell.draft ?? entry).value && !hasFormulaOutput(model.sheet.cells.get(cell.key)) &&
            format.fill === 'none' && borderProperties.every(key => format[key].style === 'none') &&
            !model.sheet.styledTables.length && !merge) continue;
        items.push({ ...cell, x, y, right, bottom, merge, format });
        if (items.length > cellLimit) return;
    }

    const printRows = fitWrappedRows(target, items, rows);
    const preview = edits.calculation?.sheets?.get(model.sheet.name);
    const charts = (preview ? preview.charts : model.sheet.charts) ?? [];
    for (const chart of charts) {
        if (!chart.start || !chart.end) continue;
        const { first, last } = occupiedChartRange(chart);
        if (first.row < range.top || first.column < range.left || last.row > range.bottom || last.column > range.right) continue;
        const graphic = window.CellBridgeWorkbookCharts.render([chart], columns, printRows, 100,
            { stale: Boolean(edits.calculation && !preview) }).firstElementChild;
        if (!graphic) continue;
        const x = parseFloat(graphic.style.left);
        const y = parseFloat(graphic.style.top);
        items.push({ graphic, x, y, right: x + parseFloat(graphic.style.width), bottom: y + parseFloat(graphic.style.height) });
    }
    return items;
}

// Pack occupied coordinates along each axis. A1 and DX10000 need two pages,
// without allocating the intervening grid or hundreds of empty pages.
function paginate(items, start, end, size) {
    items.sort((a, b) => a[start] - b[start] || b[end] - a[end]);
    let origin = items[0][start];
    for (let i = 0; i < items.length;) {
        // Keep overlapping spans together when they fit. Touching edges
        // between adjacent rows or columns are still valid page breaks.
        const first = items[i][start];
        let extent = items[i][end];
        let next = i + 1;
        while (next < items.length && items[next][start] < extent) {
            extent = Math.max(extent, items[next][end]);
            next++;
        }
        if (extent - origin > size && extent - first <= size) origin = first;
        // Oversized groups still break at individual item boundaries.
        for (; i < next; i++) {
            const item = items[i];
            if (item[end] - origin > size) origin = item[start];
            item[start + 'Origin'] = origin;
        }
    }
}

function paintCell(item, node, tables, nextX) {
    const { row, column, key, merge, draft, x, y, right, bottom, format } = item;
    const cell = document.createElement('div');
    cell.className = 'cell';
    cell.dataset.column = column;
    Object.assign(cell.style, { left: x - item.xOrigin + 'px', top: y - item.yOrigin + 'px',
        width: right - x + 'px', height: bottom - y + 'px' });
    const label = document.createElement('span');
    label.className = 'cell-label';
    cell.append(label);
    node.append(cell);
    updateRenderedCell(cell, key, row, column);
    applyTextFormat(cell, label, format, 100);
    // The grid painter only has table stripes cached for on-screen rows.
    const table = tables?.find(span => column >= span.left && column <= span.right)?.paint;
    if (table) {
        if (format.fill === 'none') {
            cell.classList.add('has-fill');
            cell.style.setProperty('--cell-fill', table.fill);
        }
        if (table.color && format.color === model.sheet.defaultFormat.color && !format.hasColor) cell.style.color = table.color;
        if (table.color && !format.explicitNotBold) cell.style.fontWeight = 'bold';
    }
    // Let left-aligned text use the empty columns omitted by sparse rendering.
    if (!merge && !table && !format.wrap && !format.indent && ['general', 'left'].includes(format.horizontal) &&
        !cell.matches('.numeric, .has-fill, .has-conditional-fill') && !draft?.numeric &&
        borderProperties.every(key => format[key].style === 'none') && nextX > right) {
        cell.style.width = nextX - x + 'px';
    }
    if (merge) {
        cell.setAttribute('aria-colspan', merge.right - column + 1);
        cell.setAttribute('aria-rowspan', merge.bottom - row + 1);
        const edge = (r, c) => appearanceAt(address({ row: r, column: c }), r, c);
        const rightEdge = edge(row, merge.right)?.right;
        const bottomEdge = edge(merge.bottom, column)?.bottom;
        if (rightEdge) cell.style.borderRight = rightEdge;
        if (bottomEdge) cell.style.borderBottom = bottomEdge;
    }
    if (draft) {
        const { text } = formattedValue({ raw: draft.value, numeric: draft.numeric, format }, model.sheet.date1904);
        return () => {
            label.textContent = text;
            cell.classList.toggle('numeric', Boolean(draft.numeric));
        };
    }
}

function paintPage(items, scale, width) {
    const page = document.createElement('div');
    page.className = 'print-page';
    const content = document.createElement('div');
    content.className = 'print-content no-grid-lines';
    content.style.transform = 'scale(' + scale + ')';
    page.append(content);
    let rendered, tables, showDraft;
    for (const [index, item] of items.entries()) {
        if (item.graphic) {
            item.graphic.style.left = item.x - item.xOrigin + 'px';
            item.graphic.style.top = item.y - item.yOrigin + 'px';
            content.append(item.graphic);
            continue;
        }
        if (rendered?.row !== item.row) {
            paintRowLabels(rendered);
            rendered = { row: item.row, node: document.createElement('div') };
            tables = tablePaintForRow(item.row);
            content.append(rendered.node);
        }
        const next = items[index + 1];
        const nextX = next?.row === item.row ? next.x : item.xOrigin + width;
        showDraft = paintCell(item, rendered.node, tables, nextX) ?? showDraft;
    }
    paintRowLabels(rendered);
    showDraft?.();
    return page;
}

export function printPages(target, range, landscape, scaling) {
    target.replaceChildren();
    const items = printItems(target, range ?? wholeSheet);
    if (!items) return tooLarge;
    if (!items.length) return 'No visible cells or charts to print.';

    // A4 with a 12 mm inset on all four sides. Always fit an individual
    // column, merged cell or chart, even at actual size.
    const width = Math.floor((landscape ? 273 : 186) * 96 / 25.4);
    const height = Math.floor((landscape ? 186 : 273) * 96 / 25.4);
    let left = Infinity, right = 0, scale = 1;
    for (const item of items) {
        left = Math.min(left, item.x);
        right = Math.max(right, item.right);
        scale = Math.min(scale, width / (item.right - item.x), height / (item.bottom - item.y));
    }
    if (scaling !== 'actual') scale = Math.min(scale, Math.max(scaling === 'auto' ? 0.6 : 0, width / (right - left)));
    paginate(items, 'x', 'right', width / scale);
    paginate(items, 'y', 'bottom', height / scale);
    const pages = new Map();
    items.sort((a, b) => a.yOrigin - b.yOrigin || a.xOrigin - b.xOrigin ||
        Boolean(a.graphic) - Boolean(b.graphic) || a.y - b.y || a.x - b.x);
    for (const item of items) {
        const key = item.xOrigin + ',' + item.yOrigin;
        if (!pages.has(key)) pages.set(key, []);
        pages.get(key).push(item);
        if (pages.size > pageLimit) return tooLarge;
    }
    const fragment = document.createDocumentFragment();
    for (const page of pages.values()) fragment.append(paintPage(page, scale, width / scale));
    target.append(fragment);
}
