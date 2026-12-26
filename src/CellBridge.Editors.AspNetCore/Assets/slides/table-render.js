import { objects } from './dom.js';
import { layoutAlignment, layoutCharacters, slidePoints } from './drawing.js';
import { cellTextFormat, effectiveFormat } from './paragraphs.js';
import { objectSelectionModifier } from './shapes.js';
import { drafts, saveState } from './state.js';

export function createTableRenderer({ cellEditor, objectEditor, tables }) {
    function renderCellText(shape, cell) {
        const text = document.createElement('div');
        // The toolbar shows the first run. Run colors and weights are relative to the table style.
        const base = { ...cellTextFormat(shape, cell), color: cell.textColor ?? '', bold: cell.bold };
        const runs = cell.textRuns ?? [];
        layoutCharacters(text, base);
        layoutAlignment(text, base.align);
        // An ancestor decoration cannot be cancelled by a child run.
        const decorateRuns = runs.length && (base.underline || base.strike);
        if (decorateRuns) text.style.textDecoration = '';
        let runIndex = 0;
        if (cell.paragraphs) {
            text.className = 'table-paragraphs';
            for (const { start, length, align } of cell.paragraphs) {
                const block = document.createElement('div');
                layoutAlignment(block, align);
                appendRuns(block, start, start + length);
                if (start) text.append('\n');
                text.append(block);
            }
        } else appendRuns(text, 0, cell.text.length);
        return text;

        function appendRuns(parent, offset, end) {
            while (offset < end) {
                const run = runs[runIndex];
                if (run && run.start + run.length <= offset) {
                    runIndex++;
                    continue;
                }
                const styled = run && run.start <= offset;
                const next = Math.min(end, styled ? run.start + run.length : run?.start ?? end);
                const value = cell.text.slice(offset, next);
                if (styled || decorateRuns) {
                    const span = document.createElement('span');
                    span.textContent = value;
                    if (styled) {
                        const typography = run.format ? effectiveFormat(shape, run.format) : base;
                        layoutCharacters(span, { ...typography, color: run.color ?? '', bold: run.bold ?? cell.bold }, 'Calibri');
                    } else layoutCharacters(span, base);
                    parent.append(span);
                } else parent.append(value);
                offset = next;
            }
        }
    }

    function renderTable(shape, interactive) {
        const table = document.createElement('table');
        table.className = 'shape-table';
        table.setAttribute('aria-label', 'Slide table');
        table.style.fontSize = slidePoints(shape.fontSize);
        const columns = document.createElement('colgroup');
        const totalWidth = shape.table.columns.reduce((total, width) => total + width, 0);
        const totalHeight = shape.table.rows.reduce((total, row) => total + row.height, 0);
        for (const width of shape.table.columns) {
            const column = document.createElement('col');
            column.style.width = (width / totalWidth * 100) + '%';
            columns.append(column);
        }
        table.append(columns);
        const body = table.createTBody();
        for (const [row, data] of shape.table.rows.entries()) {
            const tr = body.insertRow();
            tr.style.height = (data.height / totalHeight * 100) + '%';
            for (const cell of data.cells) {
                const td = tr.insertCell();
                td.colSpan = cell.colSpan;
                td.rowSpan = cell.rowSpan;
                td.style.backgroundColor = cell.fill ?? '';
                if (cell.borderColors) {
                    for (const [index, side] of ['Left', 'Right', 'Top', 'Bottom'].entries()) {
                        td.style[`border${side}Color`] = cell.borderColors[index] ?? '';
                    }
                } else {
                    td.style.borderColor = cell.border ?? '';
                }
                td.append(renderCellText(shape, cell));
                if (!interactive) continue;
                td.tabIndex = -1;
                td.dataset.row = row;
                td.dataset.column = cell.column;
                td.setAttribute('aria-label', `Row ${row + 1}, column ${cell.column + 1}${cell.text ? ', ' + cell.text : ''}`);
                td.setAttribute('aria-keyshortcuts', 'Enter F2 Shift+ArrowLeft Shift+ArrowRight Shift+ArrowUp Shift+ArrowDown Control+a Meta+a Control+c Meta+c Escape');
                td.title = 'Drag or Shift-click to select cells. Double-click or press Enter or F2 to edit.';
                td.addEventListener('focus', event => {
                    // A fast blur save may replace the canvas before the pointer's click.
                    if (drafts.cell?.saving && event.relatedTarget === drafts.cell.field) {
                        objectEditor.selectObject(shape);
                        tables.selectCell(row, cell.column);
                    }
                });
                td.addEventListener('click', event => {
                    if (event.target === drafts.cell?.field || !objects.get(shape)?.contains(td) ||
                        saveState.authoring && !drafts.cell?.saving) return;
                    if (objectSelectionModifier(event, shape)) {
                        objectEditor.toggleObject(shape);
                        return;
                    }
                    if (event.shiftKey) document.getSelection()?.removeAllRanges();
                    focusCell(td, event.shiftKey);
                });
                td.addEventListener('dblclick', event => {
                    if (event.target === drafts.cell?.field || saveState.authoring || objectSelectionModifier(event, shape) ||
                        !objects.get(shape)?.contains(td)) return;
                    objectEditor.selectObject(shape);
                    tables.selectCell(row, cell.column);
                    cellEditor.openCellEditor(undefined, cellEditor.selectedCellWord(td));
                });
            }
        }
        if (interactive) bindCellRangePointer(table, shape);
        return table;

        function focusCell(td, extend) {
            objectEditor.selectObject(shape);
            tables.selectCell(Number(td.dataset.row), Number(td.dataset.column), extend);
            td.focus({ preventScroll: true });
        }

        function bindCellRangePointer(table, shape) {
            let suppressClick = false;
            table.addEventListener('pointerdown', event => {
                if (!event.isPrimary || event.button !== 0) return;
                suppressClick = false;
                const start = event.target.closest('td[data-row]');
                if (!start || event.target === drafts.cell?.field || objectSelectionModifier(event, shape)) return;
                event.stopPropagation();
                if (saveState.authoring || drafts.cell?.composing) return;
                // Leave pointerdown's default behavior in place for a double-click on a word.
                const listeners = new AbortController();
                const { signal } = listeners;
                let last = start;
                let dragging = false;
                window.addEventListener('pointermove', move, { signal });
                window.addEventListener('pointerup', end, { signal });
                window.addEventListener('pointercancel', end, { signal });
                window.addEventListener('blur', finish, { signal });
                window.addEventListener('keydown', key => {
                    if (key.key === 'Escape') finish();
                }, { signal, capture: true });

                function move(pointer) {
                    if (pointer.pointerId !== event.pointerId) return;
                    if (!table.isConnected || saveState.authoring) return finish();
                    const td = document.elementFromPoint(pointer.clientX, pointer.clientY)?.closest('td[data-row]');
                    if (!td || td.closest('table') !== table || td === last) return;
                    if (!dragging) {
                        dragging = suppressClick = true;
                        table.toggleAttribute('data-range-dragging', true);
                        focusCell(start, event.shiftKey);
                        if (!table.isConnected || saveState.authoring) return finish();
                    }
                    last = td;
                    document.getSelection()?.removeAllRanges();
                    focusCell(td, true);
                }

                function end(pointer) {
                    if (pointer.pointerId !== event.pointerId) return;
                    if (pointer.type === 'pointerup') move(pointer);
                    finish();
                }

                function finish() {
                    listeners.abort();
                    table.removeAttribute('data-range-dragging');
                    if (dragging) document.getSelection()?.removeAllRanges();
                }
            });
            table.addEventListener('click', event => {
                if (!suppressClick || !event.detail) return;
                suppressClick = false;
                event.preventDefault();
                event.stopImmediatePropagation();
            }, true);
        }
    }

    return { renderTable };
}
