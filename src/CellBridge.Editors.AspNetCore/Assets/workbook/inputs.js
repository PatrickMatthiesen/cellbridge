import { columnNames, parseAddress, rowCount } from './addresses.js';
import {
    cellChoices, element, grid, inputNavigation, inputNavigationHelp, nextInput, previousInput, toolbar,
    validationOperator
} from './elements.js';
import { hasFormulaOutput, isBlankEntry, matchingChoice, readOnlySheet, validationOperators } from './entries.js';
import {
    activeBox, frozenColumns, frozenRows, headerWidth, headingHeight, heightOf, leftOf, projectBox, topOf,
    widthOf
} from './geometry.js';
import { indexRanges } from './index-workbook.js';
import { cursor, inputState, model } from './state.js';

export let inputColumns;

let displayedChoices;

export function updateInputNavigation() {
    const enabled = !readOnlySheet(model.sheet) && model.sheet.validations.length > 0;
    inputColumns = enabled ? indexInputColumns(model.sheet) : undefined;
    inputNavigation.hidden = !enabled;
    grid.setAttribute('aria-describedby', enabled ? 'range-help keyboard-help input-navigation-help' : 'range-help keyboard-help');
    toolbar.setAttribute('aria-describedby', enabled ? 'input-restriction' : 'workbook-tool-help');
    if (!enabled) {
        inputNavigationHelp.textContent = '';
        return;
    }
    let count = 0;
    for (const spans of inputColumns) {
        for (const { top, bottom } of spans ?? []) count += bottom - top + 1;
    }
    previousInput.disabled = nextInput.disabled = !count;
    inputNavigationHelp.textContent = count
        ? 'Use Tab or Shift+Tab between inputs.'
        : 'There are no visible inputs.';
    const label = element('input-count');
    label.textContent = count ? `${count.toLocaleString()} editable input${count === 1 ? '' : 's'}` : 'No visible inputs';
    label.title = inputNavigationHelp.textContent;
}

function indexInputColumns(worksheet) {
    const validations = worksheet.validations.flatMap(rule => indexRanges(rule.ranges, 'validation'));
    const columnValidations = columnNames.map((_, column) => widthOf(column)
        ? validations.filter(range => column >= range.left && column <= range.right) : []);
    if (!columnValidations.some(ranges => ranges.length)) return [];
    const hiddenRows = [];
    for (let row = 0; row < rowCount; row++) {
        if (heightOf(row)) continue;
        if (hiddenRows.at(-1)?.bottom === row - 1) hiddenRows.at(-1).bottom = row;
        else hiddenRows.push({ top: row, bottom: row });
    }
    const points = columnValidations.map(ranges => ranges.length ? [] : undefined);
    for (const [key, cell] of worksheet.cells) {
        const excluded = cell.readOnly || hasFormulaOutput(cell) || worksheet.links.has(key);
        if (!excluded && !worksheet.readOnlyRows.length) continue;
        const { row, column } = parseAddress(key);
        if (columnValidations[column].some(range => row >= range.top && row <= range.bottom)) {
            points[column].push({ row, kind: excluded ? 'excluded' : 'explicit' });
        }
    }
    for (const key of worksheet.internalLinks.keys()) {
        const { row, column } = parseAddress(key);
        points[column]?.push({ row, kind: 'excluded' });
    }

    // Sweep only range boundaries and stored cells. A full-height input column needs one span.
    return points.map((columnPoints, column) => {
        if (!columnPoints) return;
        const events = new Map();
        const counts = { validated: 0, restricted: 0, excluded: 0, explicit: 0 };
        const changeAt = (row, kind, delta) => {
            if (!events.has(row)) events.set(row, {});
            const changes = events.get(row);
            changes[kind] = (changes[kind] ?? 0) + delta;
        };
        const add = (top, bottom, kind) => {
            if (top > bottom) return;
            changeAt(top, kind, 1);
            changeAt(bottom + 1, kind, -1);
        };
        for (const { top, bottom } of columnValidations[column]) add(top, bottom, 'validated');
        for (const range of worksheet.readOnlyRows) {
            if (column >= range.left && column <= range.right) add(range.top, range.bottom, 'restricted');
        }
        for (const { anchor, bottom, right } of worksheet.merges) {
            if (column >= anchor.column && column <= right) {
                add(anchor.row + Number(column === anchor.column), bottom, 'excluded');
            }
        }
        for (const { top, bottom } of hiddenRows) add(top, bottom, 'excluded');
        for (const { row, kind } of columnPoints) add(row, row, kind);

        const spans = [];
        let start;
        for (const row of [...events.keys()].sort((first, second) => first - second)) {
            for (const [kind, delta] of Object.entries(events.get(row))) counts[kind] += delta;
            // Match readOnlyCell: a stored cell's flag takes precedence over read-only ranges.
            const eligible = counts.validated && !counts.excluded && (!counts.restricted || counts.explicit);
            if (eligible && start === undefined) start = row;
            else if (!eligible && start !== undefined) {
                spans.push({ top: start, bottom: row - 1 });
                start = undefined;
            }
        }
        return spans;
    });
}

export function inputRow(spans, row, step) {
    let low = 0;
    let high = spans.length;
    while (low < high) {
        const middle = Math.floor((low + high) / 2);
        const before = step > 0 ? spans[middle].bottom < row : spans[middle].top <= row;
        if (before) low = middle + 1;
        else high = middle;
    }
    const span = spans[step > 0 ? low : low - 1];
    return span && (step > 0 ? Math.max(row, span.top) : Math.min(row, span.bottom));
}

export function updateCellChoices(validation, cellAddress, entry) {
    const rule = inputState.edit ? undefined : validation?.choices && validation;
    cellChoices.hidden = !rule;
    if (!rule) return;
    if (displayedChoices !== rule) {
        const options = rule.choices.map(choice => new Option(choice, choice));
        if (rule.allowBlank) options.unshift(new Option('Clear cell', ''));
        cellChoices.replaceChildren(...options);
        displayedChoices = rule;
    }
    const choice = isBlankEntry(entry) && rule.allowBlank ? '' : matchingChoice(rule, entry);
    if (choice === undefined) cellChoices.selectedIndex = -1;
    else cellChoices.value = choice;
    cellChoices.setAttribute('aria-label', 'Choose value for ' + cellAddress);
    positionCellChoices();
}

export function positionCellChoices() {
    if (cellChoices.hidden) return;
    const { x, y } = projectBox(activeBox(), grid);
    const left = x.start;
    const right = left + x.size;
    const top = y.start;
    const bottom = top + y.size;
    const viewLeft = grid.scrollLeft + (cursor.active.column < frozenColumns ? headerWidth : leftOf(frozenColumns));
    const viewRight = grid.scrollLeft + grid.clientWidth;
    const viewTop = grid.scrollTop + (cursor.active.row < frozenRows ? headingHeight : topOf(frozenRows));
    const viewBottom = grid.scrollTop + grid.clientHeight;
    const width = cellChoices.offsetWidth;
    const height = cellChoices.offsetHeight;
    const visible = left < viewRight && right > viewLeft && top < viewBottom && bottom > viewTop &&
        viewRight - viewLeft >= width && viewBottom - viewTop >= height;
    cellChoices.style.visibility = visible ? '' : 'hidden';
    if (!visible) return;

    const beside = right + width <= viewRight ? right : left - width >= viewLeft ? left - width : right - width;
    cellChoices.style.left = Math.max(viewLeft, Math.min(beside, viewRight - width)) + 'px';
    cellChoices.style.top = Math.max(viewTop, Math.min(top, viewBottom - height)) + 'px';
}

export function initializeValidation() {
    for (const [value, label] of Object.entries(validationOperators)) {
        validationOperator.add(new Option(label, value));
        element('rule-operator').add(new Option(label, value));
    }
}
