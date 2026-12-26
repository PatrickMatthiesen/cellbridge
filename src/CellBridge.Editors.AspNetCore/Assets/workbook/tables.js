import { address, columnCount, gridRange, parseAddress, rangeAddress, rangeLabel, rowCount } from './addresses.js';
import { tableCreateHeaders, tableCreateName, tableCreateRange } from './elements.js';
import {
    containsValidation, hasFormulaOutput, originalEntry, populatedPositions, rangeHasMerges, readOnlyCell, sameValue,
    validationAt
} from './entries.js';
import { heightOf, widthOf } from './geometry.js';
import { looksLikeReference, rangeNameTaken } from './names.js';
import { edits, model } from './state.js';

export function tableRangeConflict(range, filterOnly = false) {
    if (rangeHasMerges(model.sheet, range)) return 'Choose a range without merged cells.';
    if (!filterOnly && containsValidation(range)) return 'Choose a range outside the validated inputs.';
    if (model.sheet.layout?.tables?.some(({ range: table }) =>
        table.startRow <= range.bottom + 1 && table.endRow >= range.top + 1 &&
        table.startColumn <= range.right + 1 && table.endColumn >= range.left + 1)) {
        return 'Choose a range outside existing tables.';
    }
    return '';
}

export function hasData(row, column) {
    const key = address({ row, column });
    const draft = edits.pending.get(model.sheet.name)?.get(key);
    if (draft) return draft.value !== '' || draft.formula;
    const cell = model.sheet.cells.get(key);
    return Boolean(cell?.value) || hasFormulaOutput(cell);
}

export function suggestedTableRange(first, last) {
    if (first.row !== last.row || first.column !== last.column) return rangeAddress(first, last);
    function clearOfObstacles({ top, bottom, left, right }) {
        return top >= 0 && left >= 0 && bottom < rowCount && right < columnCount &&
            !tableRangeConflict({ top, bottom, left, right });
    }
    const { row: top, column: left } = first;
    if (!hasData(top, left)) {
        for (const [rows, columns] of [[2, 2], [2, 1], [1, 2]]) {
            const bottom = top + rows - 1;
            const right = left + columns - 1;
            const range = { top, bottom, left, right };
            if (clearOfObstacles(range) && heightOf(bottom) && widthOf(right) &&
                ![...populatedPositions(range)].some(({ row, column }) => hasData(row, column))) {
                return rangeAddress(first, { row: bottom, column: right });
            }
        }
        return address(first);
    }

    // Suggest up to 64 rows and 16 columns. The field can accept any range inside the grid.
    return rangeLabel(dataRegion(first, 64, 16, clearOfObstacles));
}

export function dataRegion({ row: top, column: left }, maxRows = rowCount, maxColumns = columnCount, allowed) {
    function occupiedBand(top, bottom, left, right) {
        if (top < 0 || bottom >= rowCount || left < 0 || right >= columnCount ||
            allowed && !allowed({ top, bottom, left, right })) return false;
        for (let row = top; row <= bottom; row++) {
            for (let column = left; column <= right; column++) {
                if (hasData(row, column)) return true;
            }
        }
        return false;
    }
    let bottom = top;
    let right = left;
    while (true) {
        const oldSpan = bottom - top + right - left;
        if (bottom - top + 1 < maxRows && occupiedBand(top - 1, top - 1, left, right)) top--;
        if (bottom - top + 1 < maxRows && occupiedBand(bottom + 1, bottom + 1, left, right)) bottom++;
        // Avoid rescanning empty side columns for every row of a tall filter range.
        if (maxRows === rowCount && oldSpan !== bottom - top + right - left) continue;
        if (right - left + 1 < maxColumns && occupiedBand(top, bottom, left - 1, left - 1)) left--;
        if (right - left + 1 < maxColumns && occupiedBand(top, bottom, right + 1, right + 1)) right++;
        if (oldSpan === bottom - top + right - left) break;
    }
    return { top, bottom, left, right };
}

export function tableNameError(name, current) {
    const tables = model.workbook.sheets.flatMap(sheet => sheet.layout?.tables ?? []);
    if (!current && tables.length >= 128) return 'This workbook has reached its limit of 128 tables.';
    if (!name) return current ? 'Enter a table name.' : '';
    if (/\s/u.test(name)) return 'Table names cannot contain spaces. Try an underscore instead.';
    if (/^[RC]$/i.test(name)) return 'R and C are reserved. Enter a different table name.';
    if (current && /^(TRUE|FALSE)$/i.test(name)) return 'TRUE and FALSE are reserved. Enter a different table name.';
    if (looksLikeReference(name)) return 'Choose a name that is not a cell reference.';
    if (name.length > 255) return 'Use 255 characters or fewer for the table name.';
    if (!/^[\p{L}_\\]/u.test(name)) return 'Start the table name with a letter, underscore, or backslash.';
    if (!/^[\p{L}_\\][\p{L}\p{M}\p{Nd}_.]*$/u.test(name)) {
        return 'Use only letters, numbers, underscores, and periods after the first character.';
    }
    if (tables.some(table => table !== current && table.name.toUpperCase() === name.toUpperCase())) {
        return 'A table with that name already exists in this workbook.';
    }
    if (rangeNameTaken(name)) return 'A named range already uses that name.';
    return '';
}

function foldHeader(header) {
    // OrdinalIgnoreCase uses simple uppercase and keeps non-ASCII letters separate from ASCII.
    return Array.from(header, letter => {
        const code = letter.codePointAt(0);
        const upper = letter.toUpperCase();
        if (upper.length === letter.length && !(code > 0x7f && upper.codePointAt(0) <= 0x7f)) return upper;
        // JavaScript gives full uppercase for these Greek letters with a subscript iota.
        if (code >= 0x1f80 && code <= 0x1fa7 && (code & 8) === 0) return String.fromCodePoint(code + 8);
        if (code === 0x1fb3 || code === 0x1fc3 || code === 0x1ff3) return String.fromCodePoint(code + 9);
        return letter;
    }).join('');
}

function headerWithSuffix(name, suffix) {
    let length = 255 - suffix.length;
    const last = name.charCodeAt(length - 1);
    if (name.length > length && last >= 0xd800 && last <= 0xdbff) length--;
    return name.slice(0, length) + suffix;
}

function tableHeaderPlan({ top, left, right }) {
    const used = new Set();
    const blanks = [];
    const duplicates = [];
    const drafts = edits.pending.get(model.sheet.name);
    for (let column = left; column <= right; column++) {
        const key = address({ row: top, column });
        const cell = model.sheet.cells.get(key);
        const draft = drafts?.get(key);
        const changed = draft && !sameValue(draft, originalEntry(model.sheet, key));
        const value = changed ? draft.value : cell?.value ?? '';
        const formula = changed ? draft.formula : hasFormulaOutput(cell);
        const plain = changed ? !draft.numeric : !cell?.rawType || ['blank', 'string'].includes(cell.rawType);
        if (formula || (value && !plain)) return { headerError: key + ' needs plain text or a blank cell to be a header.' };
        if (!value) {
            if (model.sheet.internalLinks.has(key) || model.sheet.links.has(key) ||
                model.sheet.blockedLinks.has(key) || validationAt(model.sheet, key)) {
                return { headerError: key + ' cannot be filled with a header. Choose a different range or clear the headers checkbox.' };
            }
            blanks.push(column - left + 1);
            continue;
        }
        if (value.length > 255) return { headerError: 'The header in ' + key + ' must be 255 characters or fewer.' };
        const folded = foldHeader(value);
        if (used.has(folded)) {
            if (readOnlyCell(model.sheet, key) || model.sheet.blockedLinks.has(key))
                return { headerError: key + ' is read-only and its duplicate header cannot be renamed.' };
            duplicates.push({ address: key, oldName: value });
        }
        used.add(folded);
    }
    // Give blanks their usual names before assigning suffixes to duplicate headers.
    for (let index of blanks) {
        while (used.has('COLUMN' + index)) index++;
        used.add('COLUMN' + index);
    }
    const headerRenames = duplicates.map(duplicate => {
        let next = 2;
        let newName;
        do {
            newName = headerWithSuffix(duplicate.oldName, String(next++));
        } while (used.has(foldHeader(newName)));
        used.add(foldHeader(newName));
        return { ...duplicate, newName };
    });
    return { headerRenames };
}

export function tableCreationFields() {
    const name = tableCreateName.value.trim();
    const header = tableCreateHeaders.checked;
    const nameError = tableNameError(name);
    const parts = tableCreateRange.value.split(':').map(part => part.trim());
    if (parts.length > 2 || !parts.every(part => /^\$?[A-Za-z]+\$?[1-9]\d*$/.test(part))) {
        return { nameError, rangeError: 'Enter a cell or range such as C22 or C22:D23.' };
    }
    const [first, last = first] = parts.map(parseAddress);
    if (!first || !last) return { nameError, rangeError: 'Choose cells inside the sheet grid (' + gridRange + ').' };
    const range = { top: first.row, bottom: last.row, left: first.column, right: last.column };
    if (range.top > range.bottom || range.left > range.right) {
        return { nameError, rangeError: 'Enter the top-left cell first, then the bottom-right cell.' };
    }
    let rangeError = tableRangeConflict(range);
    const { headerError, headerRenames } = !rangeError && header ? tableHeaderPlan(range) : {};
    if (!rangeError && !headerError) {
        const drafts = edits.pending.get(model.sheet.name);
        for (const { key } of populatedPositions(range)) {
            const draft = drafts?.get(key);
            const formula = draft ? (draft.formula ? draft.value : '') : model.sheet.cells.get(key)?.formula;
            if (formula?.includes('[')) {
                rangeError = key + ' contains a formula that cannot be included in a new table here. Choose a different range.';
                break;
            }
        }
    }
    return { name, header, range: rangeAddress(first, last), nameError, rangeError, headerError, headerRenames,
        rows: range.bottom - range.top + 1, columns: range.right - range.left + 1 };
}
