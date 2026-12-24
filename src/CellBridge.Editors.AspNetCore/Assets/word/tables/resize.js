import { drafts, editing, writeBlocked } from '../access.js';
import { objects, paragraphDialog } from '../controls.js';
import { model } from '../document/sources.js';
import { focusAuthoredBlock, saveAuthoring } from '../objects/save.js';
import { sameObjectLayout } from '../objects/target.js';
import { updateReviewControls } from '../review/controls.js';
import { dirty } from '../save/changes.js';
import { showNotice } from '../save/notice.js';
import { session, sync, view } from '../session.js';
import { authoringCell, canResizeCell, tableCellTarget, tableZoom } from './selection.js';

export function tableSeparator(event) {
    if (!editing.canEdit || writeBlocked() || drafts.object || view.composing || paragraphDialog.open ||
        event.target.closest('.word-picture-handle')) return;
    let cell = authoringCell(event.target);
    if (!cell) return;
    const rect = cell.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    const x = event.clientX - rect.left, y = event.clientY - rect.top;
    const dx = Math.min(4, rect.width / 4), dy = Math.min(4, rect.height / 4);
    // Either side of an internal separator belongs to the preceding track.
    const column = rect.width - x <= dx || x <= dx && Number(cell.dataset.column) > 0;
    if (column && x <= dx) {
        const previous = cell.previousElementSibling;
        if (Number(previous?.dataset.column) + 1 !== Number(cell.dataset.column)) return;
        cell = previous;
    } else if (!column && y <= dy) {
        const previous = cell.closest('table').rows[cell.parentElement.rowIndex - 1];
        cell = previous?.querySelector(`:scope > [data-word-cell][data-column="${cell.dataset.column}"]`);
    } else if (!column && rect.height - y > dy) return;
    if (cell && canResizeCell(cell, column)) return { cell, column };
}

export function bindTableResize(node, dom) {
    let dragging = false;
    const cursor = edge => {
        const value = edge ? edge.column ? 'column' : 'row' : undefined;
        if (value === dom.dataset.resize) return;
        if (value) dom.dataset.resize = value;
        else delete dom.dataset.resize;
    };
    dom.addEventListener('pointerleave', () => { if (!dragging) cursor(); });
    dom.addEventListener('pointermove', event => {
        if (!dragging) cursor(!event.buttons && tableSeparator(event));
    });
    dom.addEventListener('pointerdown', event => {
        if (dragging || event.button !== 0 || event.isPrimary === false) return;
        const edge = tableSeparator(event);
        if (!edge) return;
        event.preventDefault();
        const { cell, column } = edge;
        const rect = cell.getBoundingClientRect();
        const bounds = cell.closest('table').getBoundingClientRect();
        const guide = document.createElement('div');
        guide.className = 'word-resize-guide';
        Object.assign(guide.style, column
            ? { left: rect.right + 'px', top: bounds.top + 'px', height: bounds.height + 'px' }
            : { top: rect.bottom + 'px', left: bounds.left + 'px', width: bounds.width + 'px' });
        const axis = column ? 'clientX' : 'clientY';
        const start = event[axis], zoom = tableZoom(cell);
        const extent = column ? rect.width : rect.height;
        const listeners = new AbortController();
        const options = { signal: listeners.signal, capture: true };
        // Keep both clicks on the hit cell even when its left edge edits the previous column.
        event.target.closest('td, th').setPointerCapture(event.pointerId);
        dragging = true;
        cursor(edge);
        document.body.append(guide);
        const stop = () => {
            listeners.abort();
            guide.remove();
            dragging = false;
            cursor();
        };
        window.addEventListener('blur', stop, { signal: listeners.signal });
        document.addEventListener('keydown', key => {
            if (key.key !== 'Escape') return;
            key.preventDefault();
            key.stopPropagation();
            stop();
        }, options);
        document.addEventListener('pointermove', move => {
            if (move.pointerId !== event.pointerId) return;
            const delta = move[axis] - start;
            guide.style.translate = column ? `${delta}px 0` : `0 ${delta}px`;
        }, options);
        const finish = end => {
            if (end.pointerId !== event.pointerId) return;
            stop();
            const delta = end[axis] - start;
            if (end.type === 'pointerup' && Math.abs(delta) >= 3 && zoom === tableZoom(cell))
                void resizeTable(node, cell, column, (extent + delta) / zoom);
        };
        for (const type of ['pointerup', 'pointercancel', 'lostpointercapture'])
            document.addEventListener(type, finish, options);
    });
    dom.addEventListener('dblclick', event => {
        const edge = tableSeparator(event);
        if (!edge || event.button !== 0) return;
        event.preventDefault();
        void resizeTable(node, edge.cell, edge.column);
    });
}

function fitTableSize(cell, column) {
    // Measure formatted content outside the zoomed paper and fixed grid.
    // Rows retain their current wrapping, columns use unwrapped content.
    const host = document.createElement('div');
    host.className = 'ProseMirror word-fit-measure';
    const content = host.appendChild(document.createElement('div'));
    content.className = 'word-table';
    const axis = column ? 'column' : 'row';
    const selector = `[data-table-index="${cell.dataset.tableIndex}"][data-${axis}="${cell.dataset[axis]}"]`;
    for (const item of cell.closest('table').querySelectorAll(selector)) {
        if (!canResizeCell(item, column) || item.closest('[inert]')) continue;
        const copy = item.cloneNode(true);
        copy.style.width = column ? 'max-content' : item.getBoundingClientRect().width / tableZoom(item) + 'px';
        copy.querySelectorAll('.word-row-extension').forEach(extension => extension.remove());
        content.append(copy);
    }
    document.body.append(host);
    try {
        return Math.max(...Array.from(content.children, item => item.getBoundingClientRect()[column ? 'width' : 'height']));
    } finally {
        host.remove();
    }
}

function tableWidthLimit(grid, table, rendered, scale) {
    // When max-width already applies, the rendered table measures the
    // available space directly, including inside a padded parent cell.
    if (table.fixedLayout && table.width?.unit === 'twips' && rendered < table.width.value - 1) return rendered;
    const container = grid.parentElement;
    if (!container.matches('td, th')) return container.getBoundingClientRect().width * scale;
    const style = getComputedStyle(container);
    return 15 * (container.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight));
}

function tableColumnTwips({ cell, table, column }, pixels, autoFit, otherWidths) {
    const width = pixels * 15;
    const grid = cell.closest('table');
    const bounds = grid.getBoundingClientRect();
    if (!bounds.width || !table.columns.every(value => value > 0)) return width;

    const scale = 15 / tableZoom(cell);
    const rendered = bounds.width * scale;
    const limit = tableWidthLimit(grid, table, rendered, scale);
    if (!(limit > 0)) return width;

    // Saving fixes the table at the sum of its columns. At max-width all
    // columns scale together. Drag targets the divider, AutoFit just the cell.
    const before = autoFit ? 0 : table.columns.slice(0, column).reduce((sum, value) => sum + value, 0);
    const remaining = otherWidths - before;
    let desired = width;
    if (!autoFit) {
        desired += (cell.getBoundingClientRect().left - bounds.left) * scale;
        if (table.align === 'center') {
            desired += (limit - rendered) / 2;
            if (desired + remaining <= limit) return 2 * desired + remaining - limit - before;
        }
    }
    if (desired + remaining <= limit) return desired - before;
    if (!remaining) return rendered >= limit ? table.columns[column] : limit - before;
    // desired / limit = (before + newWidth) / (otherWidths + newWidth).
    return desired >= limit ? 31_680 : desired * remaining / (limit - desired) - before;
}

export async function resizeTable(node, cell, column, pixels) {
    if (!editing.canEdit || writeBlocked() || drafts.object || view.composing || paragraphDialog.open ||
        !view.dom.contains(cell) || !authoringCell(cell) || !canResizeCell(cell, column)) return;
    const target = tableCellTarget(node, cell);
    if (!target || !sameObjectLayout(target.layout, model.sourceByKey.get(target.key))) return;
    const autoFit = pixels == null;
    if (autoFit) {
        pixels = fitTableSize(cell, column);
        if (!(pixels > 0)) return;
    }
    const { table, key } = target;
    const otherWidths = column ? table.columns.reduce((sum, width, index) =>
        sum + (index === target.column ? 0 : width || 0), 0) : 0;
    // 1,440 twips per inch at 96 CSS pixels per inch. Word limits the whole table width.
    const requested = column ? tableColumnTwips(target, pixels, autoFit, otherWidths) : pixels * 15;
    const twips = Math.min(31_680 - otherWidths, Math.max(20, Math.round(requested)));
    if (twips < 20 || twips === (column ? table.columns[target.column] : table.rows[target.row].heightTwips)) return;
    const tableEdit = { kind: column ? 'columnWidth' : 'rowHeight', row: target.row, column: target.column, size: twips / 20 };
    if (table.tableIndex) tableEdit.tableIndex = table.tableIndex;
    const pending = { kind: 'layout', key, target };
    let data;
    editing.reviewing = true;
    updateReviewControls();
    try {
        data = await saveAuthoring(pending, { tableEdit });
        objects.status.textContent = 'Table layout saved.';
    } catch (error) {
        // A failed paragraph flush has already shown its recovery actions.
        if (dirty() && sync.failure) return;
        if (error.status === 409) {
            sync.failure = { conflict: true };
            showNotice('The document changed on the server. Reopen the document to continue editing.');
        } else showNotice(session.recoveryMessage ? '' : error.message);
    } finally {
        editing.reviewing = false;
        updateReviewControls();
    }
    if (data) focusAuthoredBlock(pending, tableEdit, data);
}
