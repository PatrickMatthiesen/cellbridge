import { bindZoom } from '../editor-zoom.js';
import { byId, canvas, fields, findBar, findLines, objects, rail, thumbnails } from './dom.js';
import { paintDraftDirty } from './drafts.js';
import { updateFormatControls } from './formatting.js';
import { recoveryCommand } from './recovery.js';
import { session } from './session.js';
import { drafts, interaction, model, saveState } from './state.js';
import { thumbnailButton } from './thumbnails.js';

export function updateUnsupported(slide) {
    byId('unsupported').hidden = !slide?.hasUnsupportedContent &&
        !(model.canEdit && slide?.shapes.some(shape => shape.paragraphs.some(p => p.readOnly) || shape.table?.canEdit === false));
}

export function createNavigation({
    cellEditor, chartEditor, finder, gestures, renderer, selectObject, shapePaint, speakerNotes, textEditor, thumbnailRail,
    updateAuthoringControls,
}) {
    function selectSlide(number, reveal = true, { keepCanvas = false, keepThumbnails = false } = {}) {
        interaction.cancelDrawing?.();
        window.CellBridgeMenu?.close();
        if (!paintDraftDirty()) shapePaint.closePaintTools();
        if (!keepCanvas) {
            // Keyboard and programmatic navigation can replace a focused cell without a blur.
            if (drafts.cell && !drafts.cell.saving) {
                const { field, submitted, command, slide } = drafts.cell;
                if (field.value !== submitted) void cellEditor.commitCellEditor(drafts.cell);
                if (drafts.cell && !drafts.cell.saving) {
                    saveState.recoveryAuthoring = recoveryCommand({ ...command, text: field.value }, slide);
                    session.setRecoveryNeeded(true);
                    cellEditor.closeCellEditor(drafts.cell, false);
                }
            }
            gestures.cancelGesture();
            selectObject(undefined);
            objects.clear();
        }
        const count = model.deck.slides.length;
        model.index = Math.max(0, Math.min(number, count - 1));
        const slide = model.deck.slides[model.index];
        const previous = rail.querySelector('[aria-current]');
        const selected = thumbnailButton(model.index);
        if (previous !== selected) previous?.removeAttribute('aria-current');
        selected?.setAttribute('aria-current', 'true');
        // A retained preview can stay until its first observer entry arrives.
        if (previous !== selected && (!keepThumbnails || thumbnails.get(previous)?.visible !== undefined)) {
            thumbnailRail.updateThumbnail(previous);
        }
        thumbnailRail.updateThumbnail(selected);
        if (reveal && !model.presenting && selected && previous !== selected) {
            if (rail.contains(document.activeElement)) selected.focus({ preventScroll: true });
            thumbnailRail.revealThumbnail();
        }
        byId('position').value = count ? `Slide ${model.index + 1} of ${count}` : 'No slides';
        byId('zoom').disabled = !count;
        syncZoom();
        updateUnsupported(slide);
        byId('empty').hidden = !!count;
        canvas.hidden = !count;
        canvas.setAttribute('aria-label', 'Slide ' + (model.index + 1));
        if (!keepCanvas) {
            textEditor.selectParagraph(undefined);
            fields.clear();
            findLines.clear();
            interaction.typing = null;
            if (slide) {
                renderer.render(canvas, slide, false);
                chartEditor.restoreDraftSelection();
            } else canvas.replaceChildren();
        }
        updateFormatControls();
        updateAuthoringControls();
        speakerNotes.updateNotesPane();
        if (!findBar.hidden) finder.showFindMatch();
        if (model.presenting) canvas.dispatchEvent(new Event('slidechange'));
    }

    byId('previous').addEventListener('click', () => selectSlide(model.index - 1));
    byId('next').addEventListener('click', () => selectSlide(model.index + 1));
    byId('thumbnails-toggle').addEventListener('click', event => {
        rail.hidden = !rail.hidden;
        event.currentTarget.setAttribute('aria-pressed', String(!rail.hidden));
        if (!rail.hidden && model.deck?.slides.length) thumbnailRail.revealThumbnail();
    });
    const syncZoom = bindZoom(byId('zoom'), value => document.body.style.setProperty('--zoom', value));

    return { selectSlide };
}
