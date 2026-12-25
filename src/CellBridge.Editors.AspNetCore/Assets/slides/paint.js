import { byId, canvas, gradientForm, objects, paintButtons, paintTools, rail } from './dom.js';
import { paintDraftDirty } from './drafts.js';
import { renderDrawing } from './drawing.js';
import { canOpenSlidePanel, mayAuthor, objectCommandBlocked } from './guards.js';
import { bindToolbarMenuTrigger } from './menus.js';
import { colorHex, tablePaintHex } from './paragraphs.js';
import { canEditGradient, canPaint, canStyleShape } from './shapes.js';
import { drafts, model, selection } from './state.js';
import { objectMessage, updateDraftWarning } from './status.js';

export const paintChoices = {
    shapeFill: ['Shape fill', 'No fill', shape => shape.drawing?.fill],
    shapeOutline: ['Shape outline', 'No outline', shape => shape.drawing?.stroke],
    background: ['Slide background', 'Reset background', (_, slide) => slide.background],
};

export function createShapePaint({ runEdit }) {
    const paintPalette = byId('slide-paint-palette');
    const paintReset = byId('slide-paint-reset');
    const fillModes = byId('slide-fill-modes');
    const gradientAngle = byId('gradient-angle');
    const gradientScaled = byId('gradient-scaled');
    const gradientStop = byId('gradient-stop');
    const gradientColor = byId('gradient-color');
    const gradientPosition = byId('gradient-position');
    const gradientOpacity = byId('gradient-opacity');
    const gradientAdd = byId('gradient-add');
    const gradientRemove = byId('gradient-remove');

    function openPaintTools(kind, shape, trigger = document.activeElement, gradient = false) {
        const slide = model.deck.slides[model.index];
        if (!mayAuthor() || !slide || !canPaint(kind, shape) || !canOpenSlidePanel()) return;
        if (drafts.paint) closePaintTools(false);
        else if (window.CellBridgeSidePanel?.isOpen()) {
            if (!window.CellBridgeSidePanel.close({ restoreFocus: false })) return;
        }
        const [label, reset, readColor] = paintChoices[kind];
        const current = readColor(shape, slide);
        const anchor = shape && canvas.contains(trigger) ? objects.get(shape) : trigger;
        byId('slide-paint-label').textContent = label;
        paintReset.textContent = reset;
        const { first, hex } = window.CellBridgeColors.render(paintPalette,
            colorHex.test(current) ? current.toLowerCase() : '', applyPaint, 'slide-paint');
        drafts.paint = { kind, shape, slide, version: model.version, anchor, hex, initial: hex.value };
        const supportsGradient = kind === 'shapeFill' && canEditGradient(shape);
        // A grouped solid fill can become a gradient. Plain color edits on that
        // group member are available only when replacing an existing gradient.
        fillModes.hidden = !supportsGradient || !canStyleShape(shape) && !shape.drawing.gradient;
        showGradient(supportsGradient && (fillModes.hidden || gradient || Boolean(shape.drawing.gradient)));
        if (anchor?.matches?.('[data-slide-paint]')) anchor.setAttribute('aria-expanded', 'true');
        window.CellBridgePanel.open(paintTools, anchor, {
            docked: true,
            id: 'slides-paint-' + kind,
            title: label,
            side: canvas.contains(anchor) || rail.contains(anchor) ? 'right' : 'bottom',
            avoid: shape ? () => objects.get(shape)?.getBoundingClientRect() : undefined,
            keepOpen: paintDraftDirty,
        });
        paintTools.scrollTop = 0;
        (gradientForm.hidden ? first : gradientAngle).focus({ preventScroll: true });
    }

    function closePaintTools(restoreFocus = false) {
        if (!drafts.paint) return;
        const { anchor } = drafts.paint;
        const hadFocus = paintTools.contains(document.activeElement);
        if (anchor?.matches?.('[data-slide-paint]')) anchor.setAttribute('aria-expanded', 'false');
        clearGradientPreview();
        drafts.paint = undefined;
        paintTools.close();
        updateDraftWarning();
        if (restoreFocus && hadFocus) {
            const target = anchor?.isConnected && !anchor.matches(':disabled') ? anchor : canvas;
            target.focus({ preventScroll: true });
        }
    }

    function applyPaint(color, gradient) {
        const edit = drafts.paint;
        if (!edit || !paintTools.open) return false;
        const reason = edit.slide !== model.deck.slides[model.index] || edit.shape && edit.shape !== selection.shape
            ? 'The selection changed. Return to the original slide and object or close the color tools.'
            : edit.version !== model.version ? 'The presentation changed. Reopen the color tools.' : objectCommandBlocked();
        if (reason) {
            objectMessage(reason, true);
            return false;
        }
        if (gradient && !canEditGradient(edit.shape)) return false;
        closePaintTools(true);
        objectMessage('');
        if (gradient) void runEdit({ kind: 'shapeGradient', shape: edit.shape.id, slideId: edit.slide.slideId, gradient });
        else void runEdit({ kind: edit.kind, color: color === 'none' ? color : color.toUpperCase(),
            ...(edit.shape && { shape: edit.shape.id }) });
    }

    function showGradient(show) {
        byId('slide-fill-solid').setAttribute('aria-pressed', String(!show));
        byId('slide-fill-gradient').setAttribute('aria-pressed', String(show));
        paintPalette.hidden = paintReset.hidden = show;
        gradientForm.hidden = !show;
        if (!show) return clearGradientPreview();
        if (!drafts.paint.gradient) {
            const { drawing } = drafts.paint.shape;
            const start = tablePaintHex.test(drawing.fill) ? drawing.fill.toUpperCase() : '#2058AE';
            const end = start.startsWith('#FFFFFF') ? '#2058AE' : '#FFFFFF';
            const source = drawing.gradient ?? { angle: 0, scaled: true,
                stops: [{ offset: 0, color: start }, { offset: 1, color: end }] };
            const stops = source.stops.map(({ offset, color }) => ({ offset, color: color.toUpperCase() }));
            drafts.paint.gradient = { angle: source.angle, scaled: source.scaled, stops };
            drafts.paint.initialGradient = JSON.stringify(drafts.paint.gradient);
            gradientAngle.value = source.angle;
            gradientScaled.checked = source.scaled;
            selectGradientStop(0);
        } else updateGradient();
    }

    // PowerPoint stores stop positions in thousandths of a percent.
    const stopPercent = offset => Number((offset * 100).toFixed(3));

    function selectGradientStop(i) {
        const { stops } = drafts.paint.gradient;
        const { color, offset } = stops[i];
        gradientStop.replaceChildren(...stops.map((stop, n) =>
            new Option(`Stop ${n + 1} · ${stopPercent(stop.offset)}%`, n)));
        gradientStop.selectedIndex = i;
        gradientPosition.min = stopPercent(stops[i - 1]?.offset ?? 0);
        gradientPosition.max = stopPercent(stops[i + 1]?.offset ?? 1);
        gradientPosition.value = stopPercent(offset);
        gradientColor.value = color.slice(0, 7);
        gradientOpacity.value = Number((parseInt(color.slice(7) || 'FF', 16) * 100 / 255).toFixed(2));
        updateGradient();
    }

    function updateGradient() {
        const { shape, gradient } = drafts.paint;
        const { stops } = gradient;
        const i = gradientStop.selectedIndex;
        const stop = stops[i];
        const position = gradientPosition.valueAsNumber;
        const angle = gradientAngle.valueAsNumber;
        gradientAngle.setCustomValidity(angle >= 360 ? 'Enter an angle below 360°.' : '');
        const error = !gradientAngle.validity.valid ? 'Enter an angle from 0° to less than 360°.' :
            !gradientPosition.validity.valid ? `Enter a position from ${gradientPosition.min}% to ${gradientPosition.max}%.` :
            !gradientOpacity.validity.valid ? 'Enter an opacity from 0% to 100%.' : '';
        byId('gradient-error').textContent = error;
        gradientStop.disabled = Boolean(error);
        gradientAdd.disabled = Boolean(error) || stops.length >= 32;
        gradientRemove.disabled = Boolean(error) || stops.length <= 2;
        byId('gradient-apply').disabled = Boolean(error);
        if (!error) {
            gradient.angle = angle;
            gradient.scaled = gradientScaled.checked;
            const alpha = Math.round(gradientOpacity.valueAsNumber * 255 / 100);
            const suffix = alpha === 255 && stop.color.length === 7 ? '' : alpha.toString(16).padStart(2, '0');
            stop.color = (gradientColor.value + suffix).toUpperCase();
            stop.offset = Math.round(position * 1000) / 100000;
            gradientStop.options[i].textContent = `Stop ${i + 1} · ${stopPercent(stop.offset)}%`;
            const ramp = byId('gradient-ramp');
            const colors = stops.map(({ color, offset }) => `${color} ${stopPercent(offset)}%`);
            ramp.style.setProperty('--gradient', `linear-gradient(to right in srgb, ${colors.join(', ')})`);
            ramp.style.setProperty('--position', stopPercent(stop.offset) + '%');
            // Only replace the canvas artwork. The deck and thumbnail stay at the saved revision.
            const box = objects.get(shape);
            if (box && selection.shape === shape && drafts.paint.version === model.version) {
                const preview = renderDrawing({ ...shape, drawing: { ...shape.drawing, gradient } });
                if (preview) {
                    box.querySelector('.shape-drawing')?.remove();
                    box.prepend(preview);
                    drafts.paint.preview = preview;
                }
            }
        }
        updateDraftWarning();
    }

    function clearGradientPreview() {
        if (!drafts.paint?.preview?.isConnected) return;
        const drawing = renderDrawing(drafts.paint.shape);
        if (drawing) drafts.paint.preview.replaceWith(drawing);
        else drafts.paint.preview.remove();
        drafts.paint.preview = undefined;
    }

    function addGradientStop() {
        const { stops } = drafts.paint.gradient;
        // Split the widest interval so repeated additions leave room for every stop.
        let i = 1;
        for (let n = 2; n < stops.length; n++) {
            if (stops[n].offset - stops[n - 1].offset > stops[i].offset - stops[i - 1].offset) i = n;
        }
        const left = stops[i - 1], right = stops[i];
        const offset = Math.round((left.offset + right.offset) * 50000) / 100000;
        const channels = left.color.length === 9 || right.color.length === 9 ? 4 : 3;
        let color = '#';
        for (let n = 0; n < channels; n++) {
            const channel = stop => parseInt(stop.color.slice(1 + n * 2, 3 + n * 2) || 'FF', 16);
            color += Math.round((channel(left) + channel(right)) / 2).toString(16).padStart(2, '0');
        }
        stops.splice(i, 0, { offset, color: color.toUpperCase() });
        selectGradientStop(i);
        gradientStop.focus();
    }

    for (const button of paintButtons) {
        const kind = button.dataset.slidePaint;
        button.setAttribute('aria-expanded', 'false');
        bindToolbarMenuTrigger(button, event => {
            event.preventDefault();
            openPaintTools(kind, kind === 'background' ? undefined : selection.shape, button);
        });
    }
    paintPalette.addEventListener('input', updateDraftWarning);
    byId('slide-fill-solid').addEventListener('click', () => showGradient(false));
    byId('slide-fill-gradient').addEventListener('click', () => showGradient(true));
    gradientStop.addEventListener('change', () => selectGradientStop(gradientStop.selectedIndex));
    gradientForm.addEventListener('input', event => {
        if (event.target !== gradientStop) updateGradient();
    });
    gradientAdd.addEventListener('click', addGradientStop);
    gradientRemove.addEventListener('click', () => {
        const { stops } = drafts.paint.gradient;
        const i = gradientStop.selectedIndex;
        stops.splice(i, 1);
        selectGradientStop(Math.min(i, stops.length - 1));
        gradientStop.focus();
    });
    gradientForm.addEventListener('submit', event => {
        event.preventDefault();
        if (gradientForm.hidden || !drafts.paint?.gradient) return;
        updateGradient();
        if (gradientForm.checkValidity()) applyPaint(undefined, drafts.paint.gradient);
    });
    byId('gradient-cancel').addEventListener('click', () => closePaintTools(true));
    paintReset.addEventListener('click', () => applyPaint('none'));
    byId('slide-paint-close').addEventListener('click', () => closePaintTools(true));
    paintTools.addEventListener('close', () => {
        if (paintTools.open || !drafts.paint) return;
        const { anchor } = drafts.paint;
        if (anchor?.matches?.('[data-slide-paint]')) anchor.setAttribute('aria-expanded', 'false');
        clearGradientPreview();
        drafts.paint = undefined;
        updateDraftWarning();
        if (!window.CellBridgePanel.redirected(paintTools) && anchor?.isConnected) anchor.focus({ preventScroll: true });
    });

    return { openPaintTools, closePaintTools };
}
