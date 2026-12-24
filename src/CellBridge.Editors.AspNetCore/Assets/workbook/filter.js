import { worksheetDialogOpen } from './actions.js';
import { columnName, gridBounds, rangeLabel } from './addresses.js';
import { updateClipboardControls } from './controls.js';
import { setNotice } from './draft.js';
import { element, filterButton, filterClear, filterDialog, grid } from './elements.js';
import { conditionalRangeContains, rangeHasMerges, tableAt, textOrder } from './entries.js';
import { filterRows, filterText, redrawFilteredRows, refreshFilter } from './filter-view.js';
import { finishEdit } from './formulas.js';
import { bounds, hasVisibleSelection, rowsAt100, widthOf } from './geometry.js';
import { authoring, cursor, model } from './state.js';
import { dataRegion } from './tables.js';

let filterDraft;

const filterColumn = element('filter-column');
const filterHeader = element('filter-header');
const filterSearch = element('filter-search');
const filterAll = element('filter-all');
const filterValues = element('filter-values');

export function clearFilter() {
    if (!cursor.filterView || authoring.applying || !finishEdit()) return;
    cursor.filterView = undefined;
    if (filterDialog.open) filterDialog.close();
    setNotice();
    redrawFilteredRows();
    grid.focus({ preventScroll: true });
}

export function openFilter(anchor = filterButton, column = cursor.active.column) {
    const sheet = model.sheet;
    if (filterButton.disabled || worksheetDialogOpen() || !finishEdit() || !cursor.filterView && !hasVisibleSelection()) return;
    if (sheet !== model.sheet) return;
    let range = bounds();
    let header = true;
    const saved = model.sheet.autoFilter;
    if (anchor !== filterButton) {
        range = saved;
    } else if (cursor.filterView) {
        ({ range, header } = cursor.filterView);
        column = cursor.filterView.column;
    } else if (range.top === range.bottom && range.left === range.right) {
        const table = tableAt(cursor.active);
        if (saved && conditionalRangeContains(saved, cursor.active.row, cursor.active.column)) {
            range = saved;
        } else if (table) {
            range = gridBounds(table.range);
            header = table.header;
        } else {
            range = dataRegion(cursor.active);
        }
    }
    if (range.top === range.bottom) {
        setNotice('For a filter view, select at least two rows or a cell inside a table or data range.');
        return;
    }
    if (rangeHasMerges(model.sheet, range) || model.sheet.merges.some(merge =>
        merge.anchor.row !== merge.bottom && merge.anchor.row <= range.bottom && merge.bottom >= range.top)) {
        setNotice('Filter view cannot hide rows that cross merged cells. Select a range without merged cells.');
        return;
    }
    setNotice();
    filterDraft = { range, header, column };
    element('filter-range').textContent = rangeLabel(range);
    element('filter-reset').hidden = !cursor.filterView;
    filterHeader.checked = header;
    const savedRange = saved && header && rangeLabel(range) === rangeLabel(saved);
    element('filter-saved').hidden = !savedRange;
    filterHeader.closest('label').hidden = Boolean(savedRange);
    filterColumn.replaceChildren();
    for (let column = range.left; column <= range.right; column++) {
        if (widthOf(column)) filterColumn.add(new Option(columnName(column), String(column)));
    }
    filterColumn.value = String(filterDraft.column);
    loadFilterValues();
    window.CellBridgePanel.open(filterDialog, anchor);
    filterSearch.focus({ preventScroll: true });
}

function loadFilterValues() {
    const { range } = filterDraft;
    const column = Number(filterColumn.value);
    const header = filterHeader.checked;
    for (const option of filterColumn.options) {
        const title = header && rowsAt100[range.top] !== rowsAt100[range.top + 1]
            ? filterText(range.top, Number(option.value)) : '';
        option.textContent = columnName(Number(option.value)) + (title ? ' · ' + title : '');
    }
    const counts = new Map();
    for (const { value } of filterRows({ range, column, header })) counts.set(value, (counts.get(value) ?? 0) + 1);
    const values = [...counts.keys()].sort(textOrder.compare);
    const selected = cursor.filterView?.column === column && cursor.filterView.header === header &&
        rangeLabel(cursor.filterView.range) === rangeLabel(range)
        ? new Set(values.filter(value => cursor.filterView.selected.has(value))) : new Set(values);
    filterSearch.value = '';
    Object.assign(filterDraft, { column, header, counts, values, matches: values, selected });
    renderFilterValues();
}

const filterPageSize = 100;
const filterLabel = value => value || '(Blanks)';

function renderFilterValues(page = 0) {
    const { matches, selected, counts } = filterDraft;
    const start = page * filterPageSize;
    const stop = Math.min(start + filterPageSize, matches.length);
    filterDraft.page = page;
    filterValues.replaceChildren();
    if (!matches.length) filterValues.textContent = 'No matching values';
    for (let index = start; index < stop; index++) {
        const value = matches[index];
        const label = document.createElement('label');
        label.className = 'sort-choice';
        const input = document.createElement('input');
        input.type = 'checkbox';
        input.checked = selected.has(value);
        input.addEventListener('change', () => {
            if (input.checked) selected.add(value);
            else selected.delete(value);
            updateFilterCount();
        });
        const caption = document.createElement('span');
        caption.textContent = caption.title = filterLabel(value);
        if (!value) caption.style.fontStyle = 'italic';
        const count = document.createElement('small');
        count.textContent = counts.get(value);
        count.setAttribute('aria-hidden', 'true');
        label.append(input, caption, count);
        filterValues.append(label);
    }
    filterValues.scrollTop = 0;
    element('filter-pages').hidden = matches.length <= filterPageSize;
    element('filter-page').textContent = (start + 1) + '–' + stop + ' of ' + matches.length;
    element('filter-previous').disabled = page === 0;
    element('filter-next').disabled = stop === matches.length;
    updateFilterCount();
}

function updateFilterCount() {
    const { matches, selected } = filterDraft;
    filterAll.disabled = !matches.length;
    filterAll.checked = matches.length > 0 && selected.size === matches.length;
    filterAll.indeterminate = selected.size > 0 && !filterAll.checked;
    filterAll.nextElementSibling.textContent = filterSearch.value ? 'Select all matches' : 'Select all';
    element('filter-count').textContent = selected.size + ' of ' + matches.length + ' selected';
    element('filter-apply').disabled = !selected.size;
}

export function bindFilter() {
    filterButton.addEventListener('click', () => openFilter());
    filterColumn.addEventListener('change', loadFilterValues);
    filterHeader.addEventListener('change', loadFilterValues);
    filterSearch.addEventListener('input', () => {
        const query = filterSearch.value.toLocaleLowerCase();
        filterDraft.matches = filterDraft.values.filter(value => filterLabel(value).toLocaleLowerCase().includes(query));
        filterDraft.selected = new Set(filterDraft.matches);
        renderFilterValues();
    });
    filterAll.addEventListener('change', () => {
        filterDraft.selected = new Set(filterAll.checked ? filterDraft.matches : []);
        renderFilterValues(filterDraft.page);
    });
    element('filter-previous').addEventListener('click', () => renderFilterValues(filterDraft.page - 1));
    element('filter-next').addEventListener('click', () => renderFilterValues(filterDraft.page + 1));
    element('filter-form').addEventListener('submit', event => {
        event.preventDefault();
        if (!filterDialog.open || !filterDraft.selected.size) return;
        const { range, header, column, selected } = filterDraft;
        filterDialog.close();
        cursor.filterView = { range, header, column, selected };
        refreshFilter();
    });
    filterClear.addEventListener('click', clearFilter);
    element('filter-reset').addEventListener('click', clearFilter);
    element('filter-cancel').addEventListener('click', () => filterDialog.close());
    filterDialog.addEventListener('close', () => {
        if (filterDialog.open) return;
        filterDraft = undefined;
        filterValues.replaceChildren();
        updateClipboardControls();
        if (!window.CellBridgePanel.redirected(filterDialog)) grid.focus({ preventScroll: true });
    });
}
