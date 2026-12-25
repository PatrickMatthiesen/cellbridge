import { parseAddress, positionIndex } from './addresses.js';
import { cellDisplay } from './display.js';
import { findBar, findText, replaceResult } from './elements.js';
import { entryAt } from './entries.js';
import { formattedValue } from './format.js';
import { cellVisible } from './geometry.js';
import { appearanceAt, renderedRows } from './paint.js';
import { edits, model } from './state.js';

export let matches = new Map();
export let matchIndexes = [];

export const findPattern = flags => new RegExp(findText.value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), flags);

export function updateMatchHighlights(indexes) {
    const next = new Map();
    indexes.forEach((index, ordinal) => next.set(index, ordinal + 1));
    for (const [row, { cells }] of renderedRows) {
        for (const [column, cell] of cells) {
            const index = positionIndex({ row, column });
            if (matches.has(index) !== next.has(index)) cell.classList.toggle('match', next.has(index));
        }
    }
    matches = next;
    matchIndexes = indexes;
}

export function indexMatches(clearReplaceResult = true) {
    if (clearReplaceResult) replaceResult.textContent = '';
    if (findBar.hidden || !model.sheet || !findText.value) {
        updateMatchHighlights([]);
        return;
    }
    const pattern = findPattern('iu');
    // Empty cells outside these two maps cannot match a nonempty query.
    const candidates = new Set(model.sheet.cells.keys());
    for (const key of edits.pending.get(model.sheet.name)?.keys() ?? []) candidates.add(key);
    const found = [];
    for (const key of candidates) {
        const position = parseAddress(key);
        if (!position) continue;
        const display = cellDisplay(model.sheet, key);
        const matchesValue = pattern.test(entryAt(model.sheet, key).value) || pattern.test(display.raw) ||
            pattern.test(formattedValue(display, model.sheet.date1904,
                appearanceAt(key, position.row, position.column)?.numberCode).text);
        if (matchesValue && cellVisible(position)) found.push(positionIndex(position));
    }
    updateMatchHighlights(found.sort((a, b) => a - b));
}
