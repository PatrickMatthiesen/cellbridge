import { byId, canvas, fields, shapeButton } from './dom.js';
import { drawingSize, layout, lineMarker, presetGeometry, svgElement } from './drawing.js';
import { slidePoint } from './geometry.js';
import { busy, canOpenSlidePanel } from './guards.js';
import { bindChartInsertion } from './insert-chart.js';
import { bindToolbarMenu, menuIcon, ribbonAnchor } from './menus.js';
import { validLineSize } from './shapes.js';
import { drafts, interaction, model, saveState, selection } from './state.js';

export const lineTypes = [
    ['line', 'Line', ''],
    ['lineArrow', 'Line arrow', 'M26 20h8v-8'],
    ['lineDoubleArrow', 'Double arrow', 'M26 20h8v-8 M14 4H6v8'],
];

export function canDraw() {
    return !shapeButton.disabled && !model.peerRefreshPending && !saveState.savingText && !saveState.savingNotes;
}

export function bindInsertion({ dialogs, runEdit }) {
    bindChartInsertion(dialogs);
    const shapeDialog = byId('shape-dialog');
    const tableDialog = byId('table-dialog');

    function shapeMenuItems() {
        const outlines = {
            textBox: 'M6 9V4h7m14 0h7v5m0 6v5h-7m-14 0H6v-5m9-7h10m-5 0v8m-3 0h6',
            rect: 'M6 4h28v16H6z',
            roundRect: 'M11 4h18q5 0 5 5v6q0 5-5 5H11q-5 0-5-5V9q0-5 5-5z',
            ellipse: 'M6 12a14 8 0 1 1 28 0 14 8 0 1 1-28 0z',
            triangle: 'M20 3 35 21H5z',
            diamond: 'M20 3 35 12 20 21 5 12z',
            arrow: 'M6 8h15V3l13 9-13 9v-5H6z',
        };
        const color = byId('shape-fill').defaultValue.toUpperCase();
        const items = [];
        const pencil = menuIcon('M4 16 16 4l4 4L8 20l-5 1zM14 6l4 4');
        const draw = canDraw();
        function add(command, label, path) {
            const preview = svgElement('svg', { class: 'slide-shape-preview', viewBox: '0 0 40 24', 'aria-hidden': 'true' });
            preview.append(svgElement('path', path));
            items.push({
                label, preview, title: 'Insert ' + label.toLowerCase(),
                run: () => command.type === 'textBox' ? insertTextBox() : runEdit(command),
            }, {
                label: 'Draw ' + label.toLowerCase(), icon: pencil, disabled: !draw,
                title: draw ? 'Click to place or drag to size.' : 'Wait for saving or refreshing to finish.',
                run: () => startDrawing(command, label),
            });
        }
        for (const [type, d] of Object.entries(outlines)) {
            const label = byId('shape-type').querySelector(`[value="${type}"]`).label;
            add({ kind: 'insertShape', type, ...(type !== 'textBox' && { color }) }, label,
                { d, ...(type === 'textBox' && { fill: 'none' }) });
        }
        for (const [type, label, ends] of lineTypes) {
            add({ kind: 'insertShape', type }, label, { d: 'M6 4 34 20' + ends, fill: 'none', stroke: 'currentColor' });
        }
        return [...items, null, { label: 'Customize shape…', run: () => {
            if (!canOpenSlidePanel()) return;
            byId('shape-type').value = 'rect';
            openShapeDialog(shapeButton);
        } }];
    }

    async function insertTextBox(bounds) {
        if (await runEdit({ kind: 'insertShape', type: 'textBox', ...bounds })) {
            fields.get(selection.shape?.paragraphs[0])?.focus({ preventScroll: true });
        }
    }

    function drawBounds(type, start, end) {
        // Match CreateObjectShape's default sizes when the pointer only clicks.
        const text = type === 'textBox', line = type.startsWith('line');
        const minimum = line ? 0 : 1;
        const width = Math.min(model.deck.width, end ? Math.max(minimum, Math.abs(end.x - start.x)) : text ? 240 : 144);
        const height = Math.min(model.deck.height, end ? Math.max(minimum, Math.abs(end.y - start.y)) : text ? 60 : line ? 36 : 96);
        return {
            x: Math.min(model.deck.width - width, start.x, end?.x ?? start.x),
            y: Math.min(model.deck.height - height, start.y, end?.y ?? start.y),
            width, height,
        };
    }

    function startDrawing(command, label) {
        if (!canDraw() || !canOpenSlidePanel() || busy()) return;
        interaction.cancelDrawing?.();
        const controller = new AbortController();
        const { signal } = controller;
        const hint = byId('draw-hint').firstElementChild;
        const { type, color } = command;
        const preview = svgElement('svg', { class: 'draw-preview', 'data-type': type, 'aria-hidden': 'true' });
        preview.style.fill = color ?? 'none';
        const line = type.startsWith('line');
        const drawing = { geometry: line ? 'line' : type === 'arrow' ? 'rightArrow' : type };
        let down, start;
        interaction.cancelDrawing = cancel;
        canvas.focus({ preventScroll: true });
        canvas.classList.add('drawing');
        hint.textContent = label + (line ? ' · Click to place or drag from start to end. Esc to cancel.' :
            ' · Click to place or drag to size. Esc to cancel.');
        canvas.addEventListener('pointerdown', event => {
            if (event.button !== 0 || down) return;
            event.preventDefault();
            event.stopPropagation();
            start = slidePoint(event, canvas, model.deck);
            if (!start || busy()) return cancel();
            down = event;
            canvas.setPointerCapture?.(event.pointerId);
            hint.textContent = '';
            canvas.append(preview);
            update(event);
        }, { capture: true, signal });
        for (const kind of ['pointermove', 'pointerup', 'pointercancel', 'lostpointercapture'])
            canvas.addEventListener(kind, update, { signal });
        canvas.addEventListener('blur', cancel, { signal });
        window.addEventListener('blur', cancel, { signal });
        window.addEventListener('pagehide', cancel, { signal });
        document.addEventListener('keydown', event => {
            if (event.key !== 'Escape') return;
            event.preventDefault();
            cancel();
            ribbonAnchor(shapeButton).focus({ preventScroll: true });
        }, { capture: true, signal });

        function cancel() {
            interaction.cancelDrawing = undefined;
            controller.abort();
            if (down && canvas.hasPointerCapture?.(down.pointerId)) canvas.releasePointerCapture(down.pointerId);
            canvas.classList.remove('drawing');
            preview.remove();
            hint.textContent = '';
        }

        function update(event) {
            if (!down || down.pointerId !== event.pointerId) return;
            if (event.type === 'pointercancel' || event.type === 'lostpointercapture') return cancel();
            const point = slidePoint(event, canvas, model.deck);
            if (!point) return cancel();
            const drag = Math.hypot(event.clientX - down.clientX, event.clientY - down.clientY) >= 3;
            const bounds = drawBounds(type, start, drag ? point : undefined);
            const flipHorizontal = line && drag && point.x < start.x;
            const flipVertical = line && drag && point.y < start.y;
            if (event.type === 'pointerup') {
                cancel();
                if (!canDraw() || busy() || line && !validLineSize(bounds.width, bounds.height)) return;
                const lineFlip = flipHorizontal ? (flipVertical ? 'both' : 'horizontal') :
                    flipVertical ? 'vertical' : undefined;
                if (type === 'textBox') void insertTextBox(bounds);
                else void runEdit({ ...command, ...bounds, ...(lineFlip && { lineFlip }) });
                return;
            }
            const { width, height } = drawingSize({ ...bounds, drawing });
            layout(preview, { ...bounds, width, height });
            preview.setAttribute('viewBox', `0 0 ${width} ${height}`);
            const geometry = line ? svgElement('line', {
                x1: flipHorizontal ? bounds.width : 0, y1: flipVertical ? bounds.height : 0,
                x2: flipHorizontal ? 0 : bounds.width, y2: flipVertical ? 0 : bounds.height,
            }) : presetGeometry({ drawing, ...bounds }, width, height);
            preview.replaceChildren(geometry);
            if (type === 'lineDoubleArrow') lineMarker(preview, geometry, 'start', 'triangle', 'var(--cb-accent)');
            if (line && type !== 'line') lineMarker(preview, geometry, 'end', 'triangle', 'var(--cb-accent)');
        }
    }

    byId('insert-text-box').addEventListener('click', () => { void insertTextBox(); });
    byId('shape-type').addEventListener('change', () => {
        if (drafts.authoring?.dialog === shapeDialog) dialogs.updateAuthoringDialog();
    });
    const openShapeDialog = dialogs.bindAuthoringDialog(shapeDialog, () => {
        const type = byId('shape-type').value;
        const text = byId('shape-text').value;
        return { kind: 'insertShape', type, ...(text && { text }),
            ...(type !== 'textBox' && { color: byId('shape-fill').value.toUpperCase() }) };
    });
    bindToolbarMenu(shapeButton, 'slide-shape-menu', shapeMenuItems, 2);
    const openTableDialog = dialogs.bindAuthoringDialog(tableDialog, () => {
        const rows = byId('table-rows').valueAsNumber, columns = byId('table-columns').valueAsNumber;
        return rows * columns <= 2500 ? { kind: 'tableInsert', rows, columns } :
            'Use up to 100 rows and columns and 2,500 cells per table.';
    });

    byId('insert-table').addEventListener('click', event => openTableDialog(event.currentTarget));
}
