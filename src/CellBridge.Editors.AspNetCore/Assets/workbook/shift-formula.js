import { columnCount, columnNames, rowCount } from './addresses.js';

const formulaIdentifier = /[\p{L}_][\p{L}\p{Nd}_.]*/u.source;
const quotedSheet = /'(?:[^'\[\]:*?\/\\\p{Cc}]|'')+'/u.source;
const tableCaption = /(?:'[\[\]@#']|[^\[\]@#'\p{Cc}])+/u.source;
const tableSection = /#(?:All|Data|Headers|Totals|This Row)/.source;
const tableColumn = `\\[${tableCaption}\\]`;
const tableColumns = `${tableColumn}(?: *: *${tableColumn})?`;
const currentRowSelector = ` *@(?: *${tableColumns} *|${tableCaption})`;
const pairedSections = /\[#Data\] *, *\[#(?:Headers|Totals)\]|\[#(?:Headers|Totals)\] *, *\[#Data\]/.source;
const sectionAndColumns = `(?:\\[${tableSection}\\]|${pairedSections})(?: *, *${tableColumns})?`;
const qualifiedSelector = new RegExp(
    `(?:${tableCaption}|${currentRowSelector}| *(?:${tableSection}|${sectionAndColumns}|${tableColumns}) *)\\]`, 'iuy');
// Bare brackets are only supported for current-row references, never workbook qualifiers.
const unqualifiedSelector = new RegExp(
    `(?:${currentRowSelector}| *(?:#This Row|\\[#This Row\\](?: *, *${tableColumns})?) *)\\]`, 'iuy');
// Match complete tokens at the current position. The server validates functions and workbook bindings.
const formulaToken = new RegExp([
    ' +',
    /"(?:[^"\p{Cc}]|"")*"/u.source,
    `(?<call>${formulaIdentifier} *\\()`,
    `(?:(?<table>${formulaIdentifier}) *)?\\[`,
    `(?<sheet>(?:${formulaIdentifier}|${quotedSheet}) *! *)?` +
        /(?<fixedColumn>\$?)(?<letters>[A-Za-z]{1,3})(?<fixedRow>\$?)(?<digits>[1-9]\d*)(?![\p{L}\p{Nd}_.$])/u.source,
    `(?<name>${formulaIdentifier})`,
    /(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?/.source,
    /(?<operator><>|<=|>=|[+*/^&=<>-])|[(),:]/.source
].join('|'), 'uy');

export function shiftedFormula(value, rows, columns) {
    if (!value.startsWith('=')) return null;
    const groups = [];
    let previous = 'start';
    let shifted = '=';
    formulaToken.lastIndex = 1;
    while (formulaToken.lastIndex < value.length) {
        const token = formulaToken.exec(value);
        if (!token) return null;
        let [text] = token;
        if (text.startsWith(' ')) {
            shifted += text;
            continue;
        }
        const { call, table, sheet, fixedColumn, letters, fixedRow, digits, name, operator } = token.groups;
        if (table || text === '[') {
            const selector = table ? qualifiedSelector : unqualifiedSelector;
            selector.lastIndex = formulaToken.lastIndex;
            const match = selector.exec(value);
            if (!match) return null;
            text += match[0];
            formulaToken.lastIndex = selector.lastIndex;
        }
        const hasValue = previous === 'value' || previous === 'reference' || previous === 'rangeEnd';
        const emptyArgument = groups.at(-1) && (previous === 'call' || previous === 'comma');
        if (operator) {
            if (!hasValue && (previous === 'range' || (text !== '+' && text !== '-'))) return null;
            previous = 'operator';
        } else if (text === ')') {
            if (!groups.length || (!hasValue && !emptyArgument)) return null;
            groups.pop();
            previous = 'value';
        } else if (text === ',') {
            if (!groups.at(-1) || (!hasValue && !emptyArgument)) return null;
            previous = 'comma';
        } else if (text === ':') {
            if (previous !== 'reference') return null;
            previous = 'range';
        } else {
            if (hasValue || (previous === 'range' && (!letters || sheet))) return null;
            if (letters) {
                let column = 0;
                for (const letter of letters.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
                const row = Number(digits);
                // A name like XFE1 can look like an address but lie outside Excel's grid.
                if (column > 16384 || row > 1048576) {
                    if (sheet || fixedColumn || fixedRow || previous === 'range') return null;
                    previous = 'value';
                } else {
                    const nextRow = row + (fixedRow ? 0 : rows);
                    const nextColumn = column + (fixedColumn ? 0 : columns);
                    if (row > rowCount || column > columnCount ||
                        nextRow < 1 || nextRow > rowCount || nextColumn < 1 || nextColumn > columnCount) return null;
                    text = (sheet ?? '') + fixedColumn + (nextColumn === column ? letters : columnNames[nextColumn - 1]) +
                        fixedRow + (nextRow === row ? digits : nextRow);
                    previous = previous === 'range' ? 'rangeEnd' : 'reference';
                }
            } else if (call || text === '(') {
                groups.push(Boolean(call));
                previous = call ? 'call' : 'group';
            } else {
                if (name && /^R\d*C\d*$/i.test(name)) return null;
                previous = 'value';
            }
        }
        shifted += text;
    }
    return !groups.length && ['value', 'reference', 'rangeEnd'].includes(previous) ? shifted : null;
}
