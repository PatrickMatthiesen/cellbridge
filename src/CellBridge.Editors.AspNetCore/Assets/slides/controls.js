import { outlineStyleLabel } from './dialogs.js';
import {
    alignObjects, byId, changeLayoutButton, duplicateObjectButton,
    duplicateSlideButton, findButton, findText, layoutButton, lineStyleButton, linkButton, newSlideButton,
    objectActions, objectSelectionCount, paintButtons, presentButton, slideActions, thumbnails,
} from './dom.js';
import { paintDraftDirty } from './drafts.js';
import { updateTextTools } from './formatting.js';
import { canRenameSection, mayAuthor, slideActionAvailable } from './guards.js';
import { future, history } from './history.js';
import { canDraw } from './insert.js';
import { paintChoices } from './paint.js';
import { colorHex, editableSize } from './paragraphs.js';
import { session } from './session.js';
import {
    canAddShapeText, canArrange, canCopyObject, canDeleteObject, canEditGradient, canEditObjectBounds, canFlip, canPaint,
    canSelectTogether, canStyleOutline, canTransform, copyUnavailable,
} from './shapes.js';
import { dirty, drafts, interaction, model, notesDrafts, saveState, selection } from './state.js';
import { updateSaveStatus } from './status.js';

export function createControls({ chartEditor, dialogs, finder, pictures, shapePaint, speakerNotes, tables }) {
    document.addEventListener('editorsaveavailabilitychange', () => {
        if (model.deck) {
            updateSaveStatus();
            pictures.updatePictureTools();
        }
    });

    function updateControls() {
        if (drafts.cell) drafts.cell.field.readOnly = drafts.cell.saving || !mayAuthor();
        if (drafts.chart) chartEditor.updateChartEditor();
        if (drafts.authoring) dialogs.updateAuthoringDialog();
        const last = history.at(-1);
        const committing = saveState.savingText && (last?.key === 'fontSize' && !editableSize(last.before) ||
            last === saveState.savingMixedFormatBarrier);
        const next = future.at(-1);
        const blocked = !mayAuthor() || saveState.savingNotes || notesDrafts.size || Boolean(saveState.savingShapeText || drafts.picture);
        const unavailable = action => !action || Boolean(action.restore && (
            saveState.savingText || model.peerRefreshPending || !model.historyToken ||
            model.deck.slideManagementReadOnly &&
                ['slideMove', 'slideDuplicate', 'slideInsert', 'slideDelete', 'slideLayout', 'renameSection'].includes(action.edit)
        ));
        byId('undo').disabled = blocked || Boolean(committing) || unavailable(last);
        byId('redo').disabled = blocked || unavailable(next);
        updateAuthoringControls();
        speakerNotes.updateNotesPane();
        updateSaveStatus();
    }

    function notifyChange() {
        if (!dirty() && !saveState.failure?.conflict && !session.recoveryMessage) {
            saveState.failure = null;
            byId('notice').hidden = true;
        }
        updateControls();
        finder.refreshFind();
        session.changed();
    }

    function arrangeTooltip() {
        const shape = selection.shape;
        if (canArrange()) return 'Arrange objects';
        if (shape?.chart) {
            if (!canEditObjectBounds(shape)) return 'Chart data and delete';
            return canDeleteObject() ? 'Chart data, size, position and delete' : 'Chart data, size and position';
        }
        if (canFlip(shape) || canEditGradient(shape)) return 'Object actions';
        if (canEditObjectBounds(shape)) return 'Size and position. Layer order and deletion are unavailable inside a group.';
        if (!shape) return 'Select one object to arrange.';
        if (shape.table?.canSeparateObjects) return 'Separate the objects in Table tools to change their layer order.';
        if (shape.table?.textOnly) return byId('table-text-only').textContent;
        if (shape.groupPath && shape.table?.canEdit) {
            return canTransform(shape, 'move')
                ? 'Use the move handle to position the grouped table. Edit cells in Table tools.'
                : 'Use Table tools to edit the grouped table.';
        }
        return shape.groupPath ? 'Arrange commands are unavailable for this grouped object.' :
            'Arrange commands are unavailable for this object.';
    }

    function updateAuthoringControls() {
        const count = model.deck?.slides.length ?? 0;
        const enabled = mayAuthor();
        const slideManagementEnabled = enabled && !model.deck?.slideManagementReadOnly;
        layoutButton.disabled = newSlideButton.disabled = !slideManagementEnabled || count >= 256;
        const hasLayout = model.deck?.slides[model.index]?.canChangeLayout;
        changeLayoutButton.disabled = !slideManagementEnabled || !hasLayout;
        changeLayoutButton.title = !hasLayout && count
            ? 'Open this slide in PowerPoint to change its layout.'
            : 'Change the layout of this slide and keep its content.';
        newSlideButton.title = model.index + 1 < count
            ? 'Insert a slide after this one.'
            : 'Add a slide at the end.';
        const navigatingBlocked = Boolean(saveState.authoring && !drafts.cell?.leaving);
        byId('previous').disabled = navigatingBlocked || model.index === 0;
        byId('next').disabled = navigatingBlocked || model.index + 1 >= count;
        presentButton.disabled = !count || Boolean(saveState.authoring);
        byId('presenter-view').disabled = presentButton.disabled;
        findButton.disabled = !model.deck || Boolean(saveState.authoring);
        findText.readOnly = Boolean(saveState.authoring);
        slideActions.disabled = !enabled || !count;
        duplicateSlideButton.disabled = !slideActionAvailable('slideDuplicate');
        const movable = slideManagementEnabled && count > 1;
        for (const [button, { slide }] of thumbnails) {
            button.draggable = movable;
            const shortcuts = ['ContextMenu', 'Shift+F10'];
            const section = button.lastElementChild;
            if (section.classList.contains('thumbnail-section')) {
                const editable = canRenameSection(slide);
                section.toggleAttribute('data-editable', editable);
                section.title = section.textContent + (editable ? ' · Double-click or press F2 to rename' : '');
                if (editable) shortcuts.push('F2');
            }
            if (!newSlideButton.disabled) shortcuts.push('Control+m', 'Meta+m', 'Control+d', 'Meta+d');
            if (movable) {
                button.title = 'Drag or press Shift and an arrow key to move.';
                shortcuts.push('Shift+ArrowUp', 'Shift+ArrowDown', 'Shift+ArrowLeft', 'Shift+ArrowRight');
            } else button.removeAttribute('title');
            button.setAttribute('aria-keyshortcuts', shortcuts.join(' '));
        }
        byId('theme-colors').disabled = !enabled || !count || !model.deck?.themePalettes?.length;
        byId('theme-colors').title = enabled && count && !model.deck.themePalettes?.length
            ? 'This presentation has no editable theme colors.' : 'Change theme colors on all slides. Custom colors stay the same.';
        for (const id of ['insert-text-box', 'insert-shape', 'insert-image', 'insert-table', 'insert-chart']) {
            byId(id).disabled = !enabled || !count;
        }
        if (!canDraw()) interaction.cancelDrawing?.();
        const multiple = selection.objects.length > 1;
        const editingReason = !model.deck ? 'Load a presentation first.' : !model.canEdit ? 'This presentation is read-only.' :
            model.presenting ? 'Exit the slideshow to edit.' : 'Editing is temporarily unavailable.';
        linkButton.disabled = !enabled || selection.shape?.canEditLink !== true;
        linkButton.classList.toggle('has-link', Boolean(selection.shape?.link));
        duplicateObjectButton.disabled = !enabled || !canCopyObject(selection.shape);
        duplicateObjectButton.title = !enabled ? editingReason : duplicateObjectButton.disabled ? copyUnavailable :
            'Duplicate object (Ctrl or Cmd + D).';
        objectActions.disabled = !enabled || !(canCopyObject(selection.shape) || canDeleteObject() || canEditObjectBounds(selection.shape) ||
            canAddShapeText(selection.shape) || selection.shape?.canEditTextBox === true ||
            canFlip(selection.shape) || canEditGradient(selection.shape));
        objectActions.title = enabled ? arrangeTooltip() : editingReason;
        const canLineStyle = canStyleOutline(selection.shape);
        lineStyleButton.hidden = false;
        lineStyleButton.disabled = !enabled || !canLineStyle;
        const lineLabel = lineStyleButton.querySelector('span');
        if (canLineStyle) {
            const name = outlineStyleLabel(selection.shape);
            if (lineLabel.textContent !== name) {
                lineLabel.textContent = name;
            }
            lineStyleButton.title = selection.shape.drawing.geometry === 'line' ? 'Line width, dashes and arrowheads' :
                'Shape outline width and dash pattern';
        } else {
            lineLabel.textContent = 'Line style';
            lineStyleButton.title = !enabled ? editingReason : 'Line style · Select a line or shape.';
        }
        const slide = model.deck?.slides[model.index];
        for (const button of paintButtons) {
            const kind = button.dataset.slidePaint;
            const [label, , readColor] = paintChoices[kind];
            const available = slide && canPaint(kind, selection.shape);
            const gradient = available && kind === 'shapeFill' && selection.shape.drawing?.gradient;
            const current = gradient ? gradient.stops[0].color.slice(0, 7) : available && readColor(selection.shape, slide);
            button.disabled = !enabled || !available;
            button.title = !enabled ? editingReason : !available ? label + ' · Select an editable shape.' :
                gradient ? label + ' · Linear gradient' : label;
            button.style.setProperty('--paint-color', colorHex.test(current) ? current : '');
            button.toggleAttribute('data-empty', !colorHex.test(current));
        }
        if (drafts.paint && !paintDraftDirty()) {
            const sameSlide = enabled && drafts.paint.slide === model.deck.slides[model.index] && drafts.paint.version === model.version;
            if (!sameSlide) {
                shapePaint.closePaintTools(true);
            } else if (drafts.paint.shape && drafts.paint.shape !== selection.shape) {
                if (selection.shape && canPaint(drafts.paint.kind, selection.shape)) {
                    shapePaint.openPaintTools(drafts.paint.kind, selection.shape, drafts.paint.anchor);
                } else {
                    shapePaint.closePaintTools(true);
                }
            }
        }
        alignObjects.disabled = !enabled || !multiple || saveState.savingText;
        alignObjects.title = !enabled ? editingReason : saveState.savingText ? 'Wait for the save to finish.' :
            multiple ? 'Align selected objects or distribute three or more evenly' : selection.shape && !canSelectTogether(selection.shape) ?
                'This object cannot be aligned with other objects.' : 'Shift-click to select at least two movable objects.';
        const countLabel = multiple ? `${selection.objects.length} selected` : '';
        if (objectSelectionCount.textContent !== countLabel) objectSelectionCount.textContent = countLabel;
        selection.frame?.querySelectorAll('button, input').forEach(button => {
            button.disabled = !enabled || multiple && saveState.savingText;
        });
        pictures.updatePictureTools();
        tables.updateTableControls();
        updateTextTools();
    }

    return { updateControls, notifyChange, updateAuthoringControls };
}
