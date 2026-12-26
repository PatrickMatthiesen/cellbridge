import { cellInRange, cellsInRange } from './cell-range.js';

export function tableClipboardData(table, range, pendingFill) {
    const textRows = Array.from({ length: range.rows }, () => Array(range.columns).fill(''));
    const html = document.createElement('table');
    const body = html.createTBody();
    const htmlRows = textRows.map(() => body.insertRow());
    for (const { row, cell } of cellsInRange(table, range)) {
        const offset = row - range.row;
        const text = cell.text;
        textRows[offset][cell.column - range.column] = /["\t\r\n]/.test(text)
            ? '"' + text.replaceAll('"', '""') + '"' : text;
        const td = htmlRows[offset].insertCell();
        if (cell.colSpan > 1) td.colSpan = cell.colSpan;
        if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
        const filled = pendingFill && cellInRange(row, cell.column, cell.rowSpan, cell.colSpan, pendingFill);
        td.style.backgroundColor = (filled ? pendingFill.color : cell.fill) ?? '';
        td.style.whiteSpace = 'pre-wrap';
        text.split('\n').forEach((line, index) => {
            if (index) td.append(document.createElement('br'));
            td.append(line);
        });
    }
    return { html: html.outerHTML, text: textRows.map(row => row.join('\t')).join('\n') };
}
