import { safeWebAddress } from './dialogs.js';
import { findLines, objects } from './dom.js';
import { backgroundGradient, layout, renderDrawing } from './drawing.js';
import { canOpenSlidePanel } from './guards.js';
import { canEditObjectBounds, canSizeTable, duplicateShapeIds } from './shapes.js';
import { interaction, model, saveState } from './state.js';

export function chartGraphic({ chart, width, height }) {
    const charts = window.CellBridgeWorkbookCharts;
    // Use the same viewBox on the canvas, in thumbnails and when printing.
    // Enlarge small frames uniformly so the shared plot has room for its axes.
    const scale = Math.max(4 / 3, 132 / width, 100 / height);
    const plotWidth = Math.max(132, Math.min(width * scale, 4096));
    const plotHeight = Math.max(100, Math.min(height * scale, 4096));
    return charts?.chartGraphic(document.createDocumentFragment(), chart, plotWidth, plotHeight, {
        frame: true, savedLabel: 'Saved chart data', drawStatus: false
    });
}

export function createRenderer({ chartEditor, objectEditor, tableRenderer, tableResize, textEditor }) {
    function renderChart(box, shape, number, interactive) {
        const { chart } = shape;
        const graphic = chartGraphic(shape);
        box.classList.add('shape-chart');
        if (!graphic) {
            box.textContent = 'Chart data unavailable';
            return;
        }
        box.append(graphic);
        if (!interactive) return;
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'slide-chart-data';
        button.setAttribute('aria-controls', 'chart-pane');
        button.setAttribute('aria-label', chart.title ? 'Chart data for ' + chart.title : `View data for chart ${number + 1}`);
        button.title = 'Chart data';
        const label = document.createElement('span');
        label.setAttribute('aria-hidden', 'true');
        label.textContent = 'Chart data';
        button.append(label);
        button.addEventListener('click', () => {
            if (saveState.authoring || interaction.gesture || !canOpenSlidePanel()) return;
            objectEditor.selectObject(objects.has(shape) ? shape : undefined);
            textEditor.selectParagraph(undefined);
            chartEditor.showChartData(shape, button);
        });
        box.classList.add('chart-has-action');
        box.append(button);
    }

    function renderShape(slide, shape, number, miniature, duplicateIds, printing = false) {
        const interactive = !miniature && !printing && !model.presenting;
        const editing = interactive && model.canEdit;
        const linked = model.presenting && !miniature && !printing && !shape.table && !shape.chart && safeWebAddress(shape.link);
        const box = document.createElement(linked ? 'a' : 'div');
        box.className = 'shape';
        if (linked) {
            box.href = box.title = shape.link;
            box.target = '_blank';
            box.rel = 'noopener noreferrer';
            if (!shape.paragraphs.some(paragraph => paragraph.text.trim()))
                box.setAttribute('aria-label', 'Open ' + shape.link + ' in a new tab');
        }
        if (shape.groupMatrix) box.classList.add('grouped');
        if (shape.chart != null) {
            // Retain the shape's position in the DOM even if its geometry is invalid.
            if (shape.width > 0 && shape.height > 0 &&
                [shape.x / model.deck.width, shape.y / model.deck.height, shape.width / model.deck.width, shape.height / model.deck.height]
                    .every(value => Number.isFinite(value * 100))) {
                layout(box, shape);
                renderChart(box, shape, number, interactive);
                if (editing && box.classList.contains('chart-has-action') && (canEditObjectBounds(shape) || shape.canDeleteChart))
                    objectEditor.attachObject(box, shape, duplicateIds, number);
            } else box.hidden = true;
            return box;
        }
        layout(box, shape);
        if (editing) objectEditor.attachObject(box, shape, duplicateIds, number);
        if (shape.table) {
            const interactive = editing && objects.has(shape) && shape.table.canEdit;
            box.append(tableRenderer.renderTable(shape, interactive));
            if (interactive && canSizeTable(shape)) tableResize.addTableSeparators(box, shape);
            return box;
        }
        const drawing = renderDrawing(shape, editing && objects.has(shape));
        if (drawing) box.append(drawing);
        if (interactive && shape.drawing?.image != null) findLines.set(shape, box);
        if (!shape.paragraphs.length) {
            box.classList.add('decoration');
            return box;
        }
        textEditor.renderShapeText(box, slide, shape, number, miniature, editing, interactive);
        return box;
    }

    function render(target, slide, miniature, printing = false) {
        target.replaceChildren();
        target.style.backgroundColor = slide.background ?? '';
        target.style.backgroundImage = backgroundGradient(slide.backgroundGradient);
        const duplicateIds = !miniature && !printing && !model.presenting && model.canEdit ? duplicateShapeIds(slide) : undefined;
        slide.shapes.forEach((shape, number) => target.append(renderShape(slide, shape, number, miniature, duplicateIds, printing)));
    }

    return { renderShape, render };
}
