import { mayEditTableLayout, selectedCellElement, tableEdit } from './cell-range.js';
import { canvas, objects } from './dom.js';
import { busy, mayAuthor } from './guards.js';
import { canSizeTable, objectSelectionModifier } from './shapes.js';
import { interaction, model, selection } from './state.js';

export function createTableResize({ runEdit, selectObject }) {
    function tableAxisSize(shape, axis, at) {
        return axis === 'row' ? shape.table.rows[at].height : shape.table.columns[at];
    }

    function resizeTableAxis(shape, axis, at, size) {
        if (shape !== selection.shape || !mayEditTableLayout() || !canSizeTable(shape) || !Number.isFinite(size)) return;
        size = Math.max(1, Math.min(4096, size));
        if (Math.abs(size - tableAxisSize(shape, axis, at)) < .00008) return;
        void runEdit(axis === 'row' ? tableEdit('tableRowHeight', { row: at, height: size }) :
            tableEdit('tableColumnWidth', { column: at, width: size }));
    }

    function fitTableAxis(shape, axis, at) {
        const row = axis === 'row';
        const dimension = row ? 'height' : 'width';
        const scale = canvas.getBoundingClientRect()[dimension] / model.deck[dimension];
        if (!scale || !canSizeTable(shape)) return;
        const cells = objects.get(shape).querySelectorAll(`td[data-${axis}="${at}"] > div`);
        // Measure the rendered runs with their padding. Rows keep the current wrapping width.
        for (const text of cells) text.style[dimension] = 'max-content';
        let extent = 0;
        for (const text of cells) {
            const border = getComputedStyle(text.parentElement);
            const edge = parseFloat(row ? border.borderTopWidth : border.borderLeftWidth) || 0;
            extent = Math.max(extent, text.getBoundingClientRect()[dimension] + 2 * edge);
        }
        for (const text of cells) text.style[dimension] = '';
        if (extent > 0) resizeTableAxis(shape, axis, at, Math.ceil(extent / scale));
    }

    function addTableSeparators(box, shape) {
        for (const axis of ['row', 'column']) {
            const sizes = axis === 'row' ? shape.table.rows.map(row => row.height) : shape.table.columns;
            const total = sizes.reduce((sum, size) => sum + size, 0);
            let offset = 0;
            for (let at = 0; at < sizes.length - 1; at++) {
                offset += sizes[at];
                const line = document.createElement('span');
                line.dataset.tableAxis = axis;
                line.setAttribute('aria-hidden', 'true');
                line.style[axis === 'row' ? 'top' : 'left'] = offset / total * 100 + '%';
                line.addEventListener('click', event => {
                    if (!objectSelectionModifier(event, shape)) event.stopPropagation();
                });
                line.addEventListener('dblclick', event => {
                    if (selectAxis(event)) fitTableAxis(shape, axis, at);
                });
                line.addEventListener('pointerdown', event => {
                    if (selectAxis(event)) startTableResize(event, shape, axis, at);
                });
                box.append(line);
            }
        }

        function selectAxis(event) {
            if (event.button !== 0 || objectSelectionModifier(event, shape)) return false;
            event.stopPropagation();
            if (!mayAuthor() || busy(false) || !box.isConnected || selection.objects.length > 1) return false;
            event.preventDefault();
            selectObject(shape);
            selectedCellElement()?.focus({ preventScroll: true });
            return true;
        }
    }

    function startTableResize(event, shape, axis, at) {
        const line = event.currentTarget;
        const row = axis === 'row';
        const dimension = row ? 'height' : 'width';
        const coordinate = row ? 'clientY' : 'clientX';
        const scale = canvas.getBoundingClientRect()[dimension] / model.deck[dimension];
        if (!scale) return;
        const original = tableAxisSize(shape, axis, at);
        line.setPointerCapture?.(event.pointerId);
        interaction.tableDrag = new AbortController();
        const { signal } = interaction.tableDrag;
        for (const type of ['pointermove', 'pointerup', 'pointercancel', 'lostpointercapture'])
            window.addEventListener(type, track, { signal });
        window.addEventListener('blur', cancel, { signal });
        window.addEventListener('keydown', key => {
            if (key.key !== 'Escape') return;
            key.preventDefault();
            cancel();
        }, { signal, capture: true });

        function cancel() {
            interaction.tableDrag.abort();
            interaction.tableDrag = undefined;
            line.style.transform = '';
            if (line.hasPointerCapture?.(event.pointerId)) line.releasePointerCapture(event.pointerId);
        }

        function track(next) {
            if (next.pointerId !== event.pointerId) return;
            const delta = next[coordinate] - event[coordinate];
            const size = Math.abs(delta) < 3 ? original : Math.max(1, Math.min(4096, original + delta / scale));
            if (next.type === 'pointermove') {
                line.style.transform = `translate${row ? 'Y' : 'X'}(${(size - original) * scale}px)`;
                return;
            }
            cancel();
            if (next.type === 'pointerup' && line.isConnected) resizeTableAxis(shape, axis, at, size);
        }
    }

    return { fitTableAxis, addTableSeparators };
}
