import { address, gridRange, parseAddress } from './addresses.js';
import { mergeAt } from './entries.js';
import { model } from './state.js';

export const nameCommands = new Set(['defineName', 'editName', 'removeName']);

export function namedRangeKey(name, localSheet) {
    return (localSheet ? localSheet + '!' + name : name).toUpperCase();
}

export function resolveNamedRange(text) {
    const separator = text.lastIndexOf('!');
    if (separator < 0) return model.workbook.namedRanges.get(namedRangeKey(text, model.sheet.name)) ??
        model.workbook.namedRanges.get(namedRangeKey(text));
    const label = text.slice(0, separator);
    const sheet = label.startsWith("'") && label.endsWith("'") ? label.slice(1, -1).replaceAll("''", "'") : label;
    if (sheet) return model.workbook.namedRanges.get(namedRangeKey(text.slice(separator + 1), sheet));
}

export function visibleAddressPosition(worksheet, cellAddress) {
    const position = typeof cellAddress === 'string' ? parseAddress(cellAddress) : null;
    if (!position || address(position) !== cellAddress) return null;
    const layout = worksheet.layout;
    if ((layout?.rowHeights?.[position.row + 1] ?? layout?.defaultRowHeight) === 0 ||
        (layout?.columnWidths?.[position.column + 1] ?? layout?.defaultColumnWidth) === 0) return null;
    return position;
}

export function looksLikeReference(name) {
    const a1 = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(name);
    const a1Column = a1 && [...a1[1].toUpperCase()].reduce((column, letter) =>
        column * 26 + letter.charCodeAt(0) - 64, 0);
    return /^R[0-9]*C[0-9]*$/i.test(name) ||
        a1 && a1Column <= 16384 && Number(a1[2]) >= 1 && Number(a1[2]) <= 1048576;
}

export function rangeNameTaken(name, localSheet) {
    const key = name.toUpperCase();
    if (model.workbook.namedRanges.has(key)) return true;
    if (localSheet) return model.workbook.namedRanges.has(namedRangeKey(name, localSheet));
    return model.workbook.sheets.some(sheet => model.workbook.namedRanges.has(namedRangeKey(name, sheet.name)));
}

export function rangeNameError(name, localSheet, previousName) {
    if (name.length > 255) return 'Use 255 characters or fewer.';
    if (!/^[\p{L}_][\p{L}\p{Nd}_.]*$/u.test(name))
        return 'Start with a letter or underscore. Use letters, digits, underscores and periods.';
    if (/^(?:[RC]|TRUE|FALSE)$|^_xl(?:nm|fn|ws|pm)\./i.test(name) || looksLikeReference(name))
        return 'Choose a name other than a cell reference or reserved word.';
    const key = name.toUpperCase();
    if (key === previousName?.toUpperCase()) return;
    if (rangeNameTaken(name, localSheet) || model.workbook.sheets.some(sheet =>
        sheet.layout?.tables?.some(table => table.name.toUpperCase() === key)))
        return 'A range or table already uses that name.';
}

export function namedRangeLocation({ sheet, range, local }) {
    return (local ? 'Worksheet' : 'Workbook') + ' · ' + sheet + ' · ' + range;
}

export function internalDestination(sheet, text) {
    const worksheet = model.workbook.sheets.find(candidate => candidate.name === sheet);
    if (!worksheet) return { error: 'Choose a visible worksheet.' };
    const position = parseAddress(text);
    if (!position) return { error: 'Enter one cell in ' + gridRange + ', such as B3.' };
    const key = address(position);
    if (!visibleAddressPosition(worksheet, key)) return { error: 'Choose a cell in a visible row and column.' };
    const merge = mergeAt(position, worksheet);
    if (merge && address(merge.anchor) !== key)
        return { error: 'Use ' + address(merge.anchor) + ', the first cell of this merged area.' };
    return { link: { sheet, address: key } };
}
