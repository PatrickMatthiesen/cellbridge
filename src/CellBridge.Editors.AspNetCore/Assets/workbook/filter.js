import { canAuthorStructure, panelReview, panelSelection, worksheetDialogOpen } from './actions.js';
import { columnName, gridBounds, rangeLabel } from './addresses.js';
import { updateClipboardControls } from './controls.js';
import { setNotice } from './draft.js';
import { element, filterButton, filterClear, filterDialog, grid } from './elements.js';
import { conditionalRangeContains, rangeHasMerges, tableAt, textOrder } from './entries.js';
import { filterRows, filterText, redrawFilteredRows, refreshFilter, workbookFilterCounts } from './filter-view.js';
import { finishEdit } from './formulas.js';
import { bounds, hasVisibleSelection, rowsAt100, widthOf } from './geometry.js';
import { cellLengthLimit } from './limits.js';
import { authoring, cursor, model, submission } from './state.js';
import { dataRegion, tableRangeConflict } from './tables.js';

let filterDraft;

const filterColumn = element('filter-column');
const filterHeader = element('filter-header');
const filterSearch = element('filter-search');
const filterAll = element('filter-all');
const filterValues = element('filter-values');
const personal = element('filter-personal');
const workbook = element('filter-workbook');
const apply = element('filter-apply');
const clearColumn = element('filter-clear-column');
const clearSaved = element('filter-clear-saved');
const message = element('filter-message');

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
    if (window.CellBridgeSidePanel?.isOpen() && !authoring.applying && !filterDialog.open) {
        window.CellBridgeSidePanel.close({ restoreFocus: false });
    }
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
    const savedRange = Boolean(saved && header && rangeLabel(range) === rangeLabel(saved));
    const canSave = model.sheet.layout?.canEditAutoFilterCriteria === true && canAuthorStructure() &&
        !cursor.selectedChart && (saved ? savedRange : !tableRangeConflict(range, true));
    filterDraft = { ...panelSelection(), range, header, column, canSave, savedRange };
    element('filter-range').textContent = rangeLabel(range);
    element('filter-reset').hidden = !cursor.filterView;
    filterHeader.checked = header;
    element('filter-scope').hidden = !canSave;
    personal.checked = true;
    if (canSave && anchor !== filterButton) workbook.checked = true;
    filterColumn.replaceChildren();
    for (let column = range.left; column <= range.right; column++) {
        if (widthOf(column)) filterColumn.add(new Option(columnName(column), String(column)));
    }
    filterColumn.value = String(filterDraft.column);
    loadFilterValues();
    window.CellBridgePanel.open(filterDialog, anchor, {
        docked: true,
        id: 'sheets-filter',
        title: element('filter-heading').textContent,
    });
    (filterSearch.hidden ? filterColumn : filterSearch).focus({ preventScroll: true });
}

function saveRestriction() {
    const { range, canSave, savedRange } = filterDraft;
    if (!canSave) return '';
    if (cursor.filterView) return 'Clear your view before saving a filter.';
    if (!filterHeader.checked) return 'Saved filters need a header row.';
    if (!savedRange) {
        for (let row = range.top; row <= range.bottom; row++) {
            if (rowsAt100[row] === rowsAt100[row + 1]) return 'Choose a range without hidden rows to save a filter.';
        }
        for (let column = range.left; column <= range.right; column++) {
            if (!widthOf(column)) return 'Choose a range without hidden columns to save a filter.';
        }
    }
    return '';
}

function configureScope(column, header) {
    const { range, canSave, savedRange } = filterDraft;
    const criteria = model.sheet.layout?.autoFilterCriteria ?? [];
    const current = criteria.find(filter => filter.column === column + 1);
    const restriction = saveRestriction();
    const raw = canSave && !restriction && workbookFilterCounts(range, column);
    // An edited column can now contain a formula. Its old filter must still be removable.
    workbook.disabled = !canSave || Boolean(restriction) || !raw && !current;
    if (workbook.disabled) personal.checked = true;
    const saving = workbook.checked;
    const clearOnly = saving && !raw;
    apply.type = saving ? 'button' : 'submit';
    element('filter-heading').textContent = saving ? 'Workbook filter' : 'Filter view';
    element('filter-saved').hidden = saving || !savedRange;
    let description = 'Only you see this view. Your choices are never saved or exported.';
    if (restriction) description = restriction;
    else if (clearOnly) description = 'Clear the saved filter or choose Only my view to filter formulas and other unsupported values.';
    else if (canSave && !raw) description = 'Save filters on text, numbers, booleans or blanks. Use a private view for formulas.';
    else if (saving) description = savedRange
        ? 'Filters apply together for everyone. Clearing keeps the arrows.'
        : 'Save filter arrows on the first row and filter the workbook for everyone.';
    element('filter-description').textContent = description;
    filterHeader.closest('label').hidden = saving || savedRange;
    clearColumn.hidden = !saving || !current;
    clearColumn.textContent = 'Clear column ' + columnName(column);
    clearSaved.hidden = !saving || !criteria.length;
    element('filter-clears').hidden = clearColumn.hidden && clearSaved.hidden;
    filterSearch.hidden = filterAll.closest('.filter-options').hidden = filterValues.hidden = apply.hidden = clearOnly;
    for (const option of filterColumn.options) {
        const title = header && rowsAt100[range.top] !== rowsAt100[range.top + 1]
            ? filterText(range.top, Number(option.value)) : '';
        const active = saving && criteria.some(filter => filter.column === Number(option.value) + 1);
        option.textContent = columnName(Number(option.value)) + (title ? ' · ' + title : '') + (active ? ' · Filtered' : '');
    }
    return { saving, current: saving && current, counts: saving ? raw : new Map() };
}

function loadFilterValues() {
    const { range } = filterDraft;
    const column = Number(filterColumn.value);
    const header = filterHeader.checked;
    const { saving, current, counts } = configureScope(column, header);
    filterSearch.value = '';
    message.hidden = true;
    Object.assign(filterDraft, { column, header, saving });
    if (!counts) {
        apply.disabled = true;
        filterValues.replaceChildren();
        element('filter-pages').hidden = true;
        return;
    }
    if (!saving) {
        for (const { value } of filterRows({ range, column, header })) counts.set(value, (counts.get(value) ?? 0) + 1);
    }
    const initial = new Set(current ? current.values : counts.keys());
    if (current) {
        if (current.includeBlanks) initial.add('');
        // A cell edit can remove the last occurrence of a saved choice.
        for (const value of initial) if (!counts.has(value)) counts.set(value, 0);
    }
    const values = [...counts.keys()].sort(textOrder.compare);
    const selected = !saving && cursor.filterView?.column === column && cursor.filterView.header === header &&
        rangeLabel(cursor.filterView.range) === rangeLabel(range)
        ? new Set(values.filter(value => cursor.filterView.selected.has(value))) : new Set(initial);
    Object.assign(filterDraft, { counts, values, matches: values, selected, initial });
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
    const { matches, selected, initial, saving, values } = filterDraft;
    message.hidden = true;
    filterAll.disabled = !matches.length;
    filterAll.checked = matches.length > 0 && selected.size === matches.length;
    filterAll.indeterminate = selected.size > 0 && !filterAll.checked;
    filterAll.nextElementSibling.textContent = filterSearch.value ? 'Select all matches' : 'Select all';
    element('filter-count').textContent = selected.size + ' of ' + matches.length + ' selected';
    const unchanged = saving && selected.size === initial.size && [...selected].every(value => initial.has(value));
    apply.disabled = !selected.size || unchanged;
    apply.textContent = !saving ? 'Apply' : selected.size === values.length && !clearColumn.hidden ? 'Clear column' : 'Save filter';
}

function filterLimitMessage(column, selected) {
    if (selected.size - Number(selected.has('')) > 10000) return 'Choose up to 10,000 values per column.';
    let remaining = 262144;
    for (const criterion of model.sheet.layout.autoFilterCriteria ?? []) {
        if (criterion.column !== column + 1) {
            for (const value of criterion.values) remaining -= value.length;
        }
    }
    for (const value of selected) {
        if (value.length > cellLengthLimit) return 'Choose values with at most 32,767 characters each.';
        remaining -= value.length;
    }
    return remaining < 0 ? 'Choose fewer values. Saved filters can contain up to 262,144 characters per sheet.' : '';
}

export function bindFilter({ runStructure }) {
    function saveFilter(action) {
        if (!filterDialog.open || !filterDraft.saving || workbook.disabled || !workbook.checked) return;
        const { range, column, selected } = filterDraft;
        const clear = action !== 'set';
        const review = panelReview(filterDraft) || !clear && filterLimitMessage(column, selected);
        if (review || !canAuthorStructure() || cursor.filterView || authoring.applying || submission.changes) {
            message.textContent = review || 'Close this menu and reopen it when the workbook is ready to save.';
            message.hidden = false;
            return;
        }
        const command = {
            kind: clear ? 'clearAutoFilterCriteria' : 'setAutoFilterCriteria',
            sheet: model.sheet.name, range: rangeLabel(range)
        };
        if (action !== 'clearAll') command.filter = {
            column: column + 1, values: clear ? [] : [...selected].filter(value => value !== ''),
            includeBlanks: !clear && selected.has('')
        };
        filterDialog.close();
        void runStructure(command);
    }
    filterButton.addEventListener('click', () => openFilter());
    element('filter-scope').addEventListener('change', loadFilterValues);
    clearColumn.addEventListener('click', () => { if (!clearColumn.hidden) saveFilter('clear'); });
    clearSaved.addEventListener('click', () => { if (!clearSaved.hidden) saveFilter('clearAll'); });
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
    // Only the private view can submit implicitly when Enter is pressed in search.
    apply.addEventListener('click', () => {
        if (!filterDialog.open || !filterDraft.saving || apply.disabled) return;
        saveFilter(filterDraft.selected.size === filterDraft.values.length ? 'clear' : 'set');
    });
    element('filter-form').addEventListener('submit', event => {
        event.preventDefault();
        if (!filterDialog.open || filterDraft.saving || apply.disabled) return;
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
