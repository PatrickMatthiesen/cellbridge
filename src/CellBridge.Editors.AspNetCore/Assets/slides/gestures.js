import { canvas, objects } from './dom.js';
import { drawingSize, layout, layoutFrame, slidePoints } from './drawing.js';
import { alignmentAnchors, lineEndpointChange, moveObjectsEdit, selectionBounds, transformBounds, transformEdit } from './geometry.js';
import { mayAuthor } from './guards.js';
import { canAddShapeText, canSelectTogether, canTransform } from './shapes.js';
import { drafts, interaction, model, saveState, selection } from './state.js';
import { nearestField } from './text.js';

export function createGestures({ runEdit, selectObject, textEditor }) {
    function startGesture(event, shape, edge = 'move') {
        if (event.button === 0) drafts.cell?.field.blur();
        if (event.button !== 0 || !mayAuthor() || interaction.composingField || interaction.gesture || !canTransform(shape, edge)) return;
        const multiple = edge === 'move' && selection.objects.length > 1 && selection.objects.includes(shape);
        if (multiple && saveState.savingText) return;
        const { width, height } = canvas.getBoundingClientRect();
        if (!width || !height) return;
        event.preventDefault();
        if (!multiple) selectObject(shape);
        textEditor.selectParagraph(undefined);
        const handle = event.currentTarget.dataset.handle;
        (handle ? event.currentTarget : objects.get(shape)).focus({ preventScroll: true });
        const shapes = multiple ? selection.objects : [shape];
        const frame = multiple ? selectionBounds(shapes) : shape;
        interaction.gesture = { shape, shapes, frame, edge, pointer: event.pointerId, x: event.clientX, y: event.clientY,
            scaleX: model.deck.width / width, scaleY: model.deck.height / height };
        if (multiple && !handle) interaction.gesture.clickTarget = event.target.closest('textarea, td') ?? objects.get(shape);
        else if (!handle && event.target.matches('.shape-text, .paragraph')) interaction.gesture.textInterior = true;
        if (edge === 'rotate') {
            const rect = objects.get(shape).getBoundingClientRect();
            const cx = rect.left + rect.width / 2, cy = rect.top + rect.height / 2;
            const angle = point => Math.atan2(point.clientY - cy, point.clientX - cx) * 180 / Math.PI;
            const origin = angle(event);
            interaction.gesture.angle = point => (shape.drawing.rotation ?? 0) + angle(point) - origin;
        } else if (edge === 'move') {
            interaction.gesture.anchors = alignmentAnchors(frame);
            const targets = model.deck.slides[model.index].shapes.filter(other => !shapes.includes(other)).map(alignmentAnchors);
            interaction.gesture.guides = [
                [0, model.deck.width / 2, model.deck.width, ...targets.flatMap(target => target[0])],
                [0, model.deck.height / 2, model.deck.height, ...targets.flatMap(target => target[1])],
            ];
        }
        // Keep both clicks targeted at the shape when starting an inline text edit.
        interaction.gesture.capture = !handle && !multiple && canAddShapeText(shape) ? objects.get(shape) : canvas;
        interaction.gesture.capture.setPointerCapture?.(event.pointerId);
    }

    function previewBounds(shape, bounds) {
        const box = objects.get(shape);
        const preview = { ...shape, ...bounds };
        layout(box, preview);
        const drawing = box.querySelector('.shape-drawing');
        if (!drawing) return;
        const { width, height } = drawingSize(preview);
        drawing.style.width = slidePoints(width);
        drawing.style.height = slidePoints(height);
        if (shape.drawing.geometry === 'line') {
            drawing.setAttribute('viewBox', `0 0 ${width} ${height}`);
            for (const line of drawing.querySelectorAll('line')) {
                line.setAttribute('x2', preview.width);
                line.setAttribute('y2', preview.height);
            }
        } else if (bounds?.width != null) drawing.setAttribute('preserveAspectRatio', 'none');
        else drawing.removeAttribute('preserveAspectRatio');
    }

    function alignDrag(axis, delta, tolerance) {
        let guide;
        let adjustment = tolerance;
        for (const point of interaction.gesture.anchors[axis]) {
            for (const target of interaction.gesture.guides[axis]) {
                const offset = target - (point + delta);
                if (Math.abs(offset) < Math.abs(adjustment)) {
                    guide = target;
                    adjustment = offset;
                }
            }
        }
        return guide === undefined ? { delta } : { delta: delta + adjustment, guide };
    }

    function showAlignmentGuide(axis, position) {
        let line = canvas.querySelector(`.alignment-guide[data-axis="${axis}"]`);
        if (position === undefined) {
            line?.remove();
            return;
        }
        if (!line) {
            line = document.createElement('span');
            line.className = 'alignment-guide';
            line.dataset.axis = axis;
            line.setAttribute('aria-hidden', 'true');
            canvas.append(line);
        }
        const vertical = axis === 'x';
        line.style[vertical ? 'left' : 'top'] = 100 * position / (vertical ? model.deck.width : model.deck.height) + '%';
    }

    function normalizeRotation(degrees, step = 1) {
        return (Math.round(degrees / step) * step % 360 + 360) % 360;
    }

    function turnObject(shape, delta) {
        if (selection.shape === shape && !interaction.gesture && canTransform(shape, 'rotate')) {
            const rotation = normalizeRotation((shape.drawing.rotation ?? 0) + delta);
            void runEdit({ kind: 'rotate', shape: shape.id, rotation });
        }
    }

    function moveGesture(event) {
        if (event.pointerId !== interaction.gesture?.pointer) return;
        const dx = event.clientX - interaction.gesture.x, dy = event.clientY - interaction.gesture.y;
        if (!interaction.gesture.last && Math.hypot(dx, dy) < 3) return;
        interaction.gesture.last = { clientX: event.clientX, clientY: event.clientY, pointerId: event.pointerId };
        canvas.classList.add('transforming');
        if (interaction.gesture.angle) {
            const { shape } = interaction.gesture;
            const rotation = interaction.gesture.rotation = normalizeRotation(interaction.gesture.angle(event), event.shiftKey ? 15 : 1);
            const drawing = { ...shape.drawing, rotation };
            previewBounds(shape, { drawing });
            layoutFrame({ ...shape, drawing });
            selection.frame.dataset.rotation = rotation + '°';
            selection.frame.style.setProperty('--counter-rotation', -rotation + 'deg');
            return;
        }
        if (interaction.gesture.edge.startsWith('line-')) {
            const { shape, edge, scaleX, scaleY } = interaction.gesture;
            const change = lineEndpointChange(shape, edge.slice(5), dx * scaleX, dy * scaleY, model.deck);
            interaction.gesture.lineEdit = change?.edit;
            if (change) {
                previewBounds(shape, change.preview);
                layoutFrame(change.preview);
            }
            return;
        }
        let horizontal = { delta: dx * interaction.gesture.scaleX }, vertical = { delta: dy * interaction.gesture.scaleY };
        if (interaction.gesture.anchors && !event.altKey) {
            horizontal = alignDrag(0, horizontal.delta, 6 * interaction.gesture.scaleX);
            vertical = alignDrag(1, vertical.delta, 6 * interaction.gesture.scaleY);
        }
        showAlignmentGuide('x', horizontal.guide);
        showAlignmentGuide('y', vertical.guide);
        const { shapes, frame, edge } = interaction.gesture;
        const dxPoints = horizontal.delta, dyPoints = vertical.delta;
        interaction.gesture.bounds = shapes.map(shape => transformBounds(shape, edge, dxPoints, dyPoints));
        shapes.forEach((shape, i) => previewBounds(shape, interaction.gesture.bounds[i]));
        layoutFrame({ ...frame, ...transformBounds(frame, edge, dxPoints, dyPoints) });
    }

    function cancelGesture(restore = true) {
        if (!interaction.gesture) return;
        const { shapes, frame, pointer, capture } = interaction.gesture;
        interaction.gesture = undefined;
        if (capture.hasPointerCapture?.(pointer)) capture.releasePointerCapture(pointer);
        canvas.classList.remove('transforming');
        if (selection.frame) delete selection.frame.dataset.rotation;
        showAlignmentGuide('x');
        showAlignmentGuide('y');
        if (restore) {
            shapes.forEach(shape => previewBounds(shape));
            layoutFrame(frame);
        }
    }

    function finishGesture(event) {
        if (event.pointerId !== interaction.gesture?.pointer) return;
        if (event.type === 'pointerup') moveGesture(event);
        const { shape, shapes, bounds, clickTarget, textInterior, edge, rotation, lineEdit } = interaction.gesture;
        if (event.type === 'pointerup' && edge === 'rotate') {
            if (rotation == null) {
                cancelGesture();
                turnObject(shape, 90);
            } else if (rotation !== shape.drawing.rotation) {
                void runEdit({ kind: 'rotate', shape: shape.id, rotation }, undefined, shapes);
            }
        } else if (event.type === 'pointerup' && lineEdit) {
            void runEdit(lineEdit, undefined, shapes);
        } else if (event.type === 'pointerup' && bounds) {
            const edit = shapes.length > 1 ? moveObjectsEdit(shapes, bounds) : transformEdit(shape, bounds[0], .00008);
            if (edit) void runEdit(edit, undefined, shapes);
        }
        cancelGesture();
        if (event.type === 'pointerup' && !bounds)
            (textInterior ? nearestField(shape, event) : clickTarget)?.click();
    }

    function transformObject(shape, bounds) {
        const edit = transformEdit(shape, bounds, .00008);
        if (edit) void runEdit(edit);
    }

    function moveLineEndpoint(shape, edge, dx, dy) {
        const edit = lineEndpointChange(shape, edge.slice(5), dx, dy, model.deck)?.edit;
        if (edit) void runEdit(edit);
    }

    function moveObjects(shapes, positions) {
        if (!mayAuthor() || saveState.savingText || interaction.gesture || !shapes.every(shape => objects.has(shape) && canSelectTogether(shape))) return;
        const edit = moveObjectsEdit(shapes, positions);
        if (edit) void runEdit(edit);
    }

    function alignSelectedObjects(direction) {
        const horizontal = ['left', 'center', 'right'].indexOf(direction);
        const vertical = ['top', 'middle', 'bottom'].indexOf(direction);
        if (selection.objects.length < 2 || horizontal < 0 && vertical < 0) return;
        const axis = Number(vertical >= 0);
        const edge = axis ? vertical : horizontal;
        const target = alignmentAnchors(selectionBounds(selection.objects))[axis][edge];
        moveObjects(selection.objects, selection.objects.map(shape => {
            const delta = target - alignmentAnchors(shape)[axis][edge];
            return { x: shape.x + (axis ? 0 : delta), y: shape.y + (axis ? delta : 0) };
        }));
    }

    function distributeObjects(axis) {
        const shapes = selection.objects;
        if (shapes.length < 3) return;
        // Use the rotated outlines for spacing. Keep the two end objects fixed
        // and preserve selection order for the atomic move and its undo.
        const ordered = shapes.map((shape, index) => {
            const [start, center, end] = alignmentAnchors(shape)[axis];
            return { start, center, end, index };
        }).sort((a, b) => a.center - b.center || a.start - b.start);
        const extent = ordered.at(-1).end - ordered[0].start;
        const occupied = ordered.reduce((total, item) => total + item.end - item.start, 0);
        const gap = (extent - occupied) / (ordered.length - 1);
        const positions = shapes.map(({ x, y }) => ({ x, y }));
        let next = ordered[0].end + gap;
        for (const { index, start, end } of ordered.slice(1, -1)) {
            positions[index][axis ? 'y' : 'x'] += next - start;
            next += end - start + gap;
        }
        moveObjects(shapes, positions);
    }

    canvas.addEventListener('pointermove', moveGesture);
    for (const type of ['pointerup', 'pointercancel', 'lostpointercapture']) canvas.addEventListener(type, finishGesture);

    for (const type of ['keydown', 'keyup']) document.addEventListener(type, event => {
        if (interaction.gesture?.last && event.key === (interaction.gesture.angle ? 'Shift' : 'Alt'))
            moveGesture({ ...interaction.gesture.last, altKey: event.altKey, shiftKey: event.shiftKey });
    });

    return {
        startGesture, previewBounds, turnObject, cancelGesture, transformObject, moveLineEndpoint, moveObjects, alignSelectedObjects,
        distributeObjects,
    };
}
