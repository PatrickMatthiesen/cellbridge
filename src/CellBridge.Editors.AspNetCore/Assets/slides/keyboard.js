import { cellFormatReason, selectedCellElement } from './cell-range.js';
import {
    byId, canvas, fields, findBar, findText, linkButton, newSlideButton, notesField, objects, pictureAlt, rail,
} from './dom.js';
import { selectedTextFormat } from './formatting.js';
import { transformBounds } from './geometry.js';
import { canSavePictureDraft, mayAuthor, pictureAvailable } from './guards.js';
import { session } from './session.js';
import { canAddShapeText, canStyleLine, canTransform } from './shapes.js';
import { drafts, interaction, model, saveState, selection } from './state.js';

export function bindKeyboard({
    cellEditor, dialogs, finder, gestures, moveHistory, objectClipboard, objectCommands, objectEditor, pictures,
    selectSlide, slideMenu, slideShow, tables, textEditor, thumbnailRail,
}) {
    function objectKey(event, key) {
        const { target } = event;
        if (!canvas.contains(target) || !target.matches('.selectable, .object-handle, td[data-row]')) return false;
        const focusedShape = target.matches('.selectable') && [...objects.keys()].find(shape => objects.get(shape) === target);
        if (key === ' ' && event.shiftKey && focusedShape) {
            objectEditor.toggleObject(focusedShape);
            return true;
        }
        if (key === 'escape') {
            const table = objects.get(selection.shape);
            if (target.matches('td[data-row]') && table?.contains(target)) {
                tables.clearCellSelection();
                table.focus({ preventScroll: true });
            } else {
                objectEditor.selectObject(undefined);
                canvas.focus({ preventScroll: true });
            }
            return true;
        }
        const vector = { arrowleft: [-1, 0], arrowright: [1, 0], arrowup: [0, -1], arrowdown: [0, 1] }[key];
        const step = event.shiftKey ? 10 : 1;
        if (focusedShape?.table?.textOnly && key === 'enter') objectEditor.selectObject(focusedShape);
        if (selection.objects.length > 1) {
            if (vector && (!focusedShape || selection.objects.includes(focusedShape))) {
                const [dx, dy] = vector;
                gestures.moveObjects(selection.objects, selection.objects.map(shape => transformBounds(shape, 'move', dx * step, dy * step)));
            }
            return Boolean(vector || key === 'enter' || key === 'delete');
        }
        if (focusedShape && canAddShapeText(focusedShape) && mayAuthor() &&
            (key === 'enter' || key === 'f2' || [...event.key].length === 1)) {
            textEditor.beginShapeText(focusedShape, key === 'enter' || key === 'f2' ? '' : event.key);
            return true;
        }
        if (focusedShape && (vector || key === 'enter' || key === 'delete')) objectEditor.selectObject(focusedShape);
        if (!selection.shape) return false;
        const tableCell = target.matches('td[data-row]');
        if (tableCell && objects.get(selection.shape)?.contains(target)) {
            if (key === 'tab') {
                const next = cellEditor.adjacentCell(target, event.shiftKey);
                if (next) cellEditor.focusCell(next);
                return Boolean(next);
            }
            if (event.keyCode !== 229 && (key === 'enter' || key === 'f2' || [...event.key].length === 1)) {
                cellEditor.focusCell(target);
                cellEditor.openCellEditor(key === 'enter' || key === 'f2' ? undefined : event.key);
                return true;
            }
        }
        if (key === 'enter' && target.matches('.selectable')) {
            if (pictureAvailable(selection.shape)) {
                const button = drafts.picture?.shape !== selection.shape ? byId('picture-resume') :
                    drafts.picture.layer?.querySelector('button') ?? pictureAlt;
                (drafts.picture ? button : byId('replace-image')).focus();
                return true;
            }
            if (canStyleLine(selection.shape)) {
                dialogs.openLineStyleEditor(selection.shape);
                return true;
            }
            if (selection.shape.chart) {
                target.querySelector('.slide-chart-data').click();
                return true;
            }
            const cell = selectedCellElement() ?? target.querySelector('td[data-row]');
            if (cell) tables.selectCell(Number(cell.dataset.row), Number(cell.dataset.column));
            (cell ?? target.querySelector('textarea') ?? target).focus({ preventScroll: true });
            return true;
        }
        if (key === 'delete' && !tableCell) {
            if (!event.repeat && mayAuthor()) objectCommands.objectAction('deleteObject');
            return true;
        }
        if (!vector) return false;
        const [dx, dy] = vector;
        if (tableCell) {
            const cell = selection.cell;
            if (!cell) return true;
            const row = dy ? cell.row + (dy > 0 ? cell.rowSpan : dy) : cell.gridRow;
            const column = dx ? cell.column + (dx > 0 ? cell.colSpan : dx) : cell.gridColumn;
            tables.selectCell(row, column, event.shiftKey);
            selectedCellElement()?.focus({ preventScroll: true });
        } else if (mayAuthor()) {
            const edge = target.dataset.handle ?? 'move';
            if (edge === 'rotate') gestures.turnObject(selection.shape, (dx || dy) * (event.shiftKey ? 15 : 1));
            else if (canTransform(selection.shape, edge)) {
                if (edge.startsWith('line-')) gestures.moveLineEndpoint(selection.shape, edge, dx * step, dy * step);
                else gestures.transformObject(selection.shape, transformBounds(selection.shape, edge, dx * step, dy * step));
            }
        }
        return true;
    }

    document.addEventListener('keydown', event => {
        const { target } = event;
        if (!model.deck || event.isComposing || event.altKey || event.defaultPrevented ||
            target.closest?.('dialog, #chart-pane') || window.CellBridgeMenu?.isOpen) return;
        const key = event.key.toLowerCase();
        if ((!saveState.authoring || saveState.authoring.replay) && !model.presenting && (event.ctrlKey || event.metaKey) &&
            (key === 'z' || key === 'y') && !(target instanceof HTMLInputElement)) {
            event.preventDefault();
            moveHistory(key === 'y' || event.shiftKey);
            return;
        }
        if (saveState.authoring) return;
        if (key === 'escape' && document.querySelector('.slide-dialog[open]')) return;
        if (event.ctrlKey || event.metaKey) {
            const thumbnail = target.closest?.('.thumbnail');
            const textControl = target.closest?.('input, textarea, select, [contenteditable]:not([contenteditable="false"])');
            if (key === 'a' && !event.shiftKey && selection.cell && target.matches?.('td[data-row]') &&
                objects.get(selection.shape)?.contains(target)) {
                document.getSelection()?.removeAllRanges();
                tables.selectAllCells();
                selectedCellElement()?.focus({ preventScroll: true });
            } else if ((window.CellBridgeCommands?.isLinkShortcut?.(event) ?? (key === 'k' && !event.shiftKey && event.keyCode !== 229)) &&
                !linkButton.disabled && !interaction.composingField && notesField.compositionSlide == null &&
                (objectClipboard.focusedObjectTarget(target) || target === fields.get(selection.paragraph))) {
                if (!event.repeat) dialogs.openLinkEditor(textControl ?? objects.get(selection.shape));
            } else if (!event.shiftKey && !event.repeat && !interaction.composingField && !newSlideButton.disabled &&
                ((key === 'm' && (!textControl || canvas.contains(textControl))) || (key === 'd' && thumbnail))) {
                if (thumbnail && !thumbnail.hasAttribute('aria-current')) selectSlide([...rail.children].indexOf(thumbnail));
                if (key === 'm') void slideMenu.insertSlide();
                else slideMenu.slideAction('slideDuplicate');
            } else if (key === 'd' && !event.shiftKey && !model.presenting && !textControl && objectClipboard.focusedObjectTarget(target)) {
                if (!event.repeat) objectClipboard.duplicateObject(selection.shape);
            } else if (key === 'f' && !event.shiftKey && !model.presenting) finder.openFind();
            else if (key === 's' && canSavePictureDraft()) void pictures.applyPictureEdit();
            else if (key === 's') session.flush({ explicit: true });
            else if (!event.shiftKey && (key === 'b' || key === 'i' || key === 'u') &&
                (target === fields.get(selection.paragraph) || target === selectedCellElement() && !cellFormatReason())) {
                const mark = key === 'b' ? 'bold' : key === 'i' ? 'italic' : 'underline';
                textEditor.applyFormat(mark, !selectedTextFormat()[mark]);
            } else if (event.target instanceof HTMLInputElement) return;
            else return;
        } else if (key === 'escape' && interaction.gesture) gestures.cancelGesture();
        else if (key === 'escape' && drafts.picture && !model.presenting) pictures.closePictureEdit(true);
        else if (key === 'escape' && !findBar.hidden) finder.closeFind();
        else if (key === 'escape' && selection.objects.length > 1) {
            objectEditor.selectObject(undefined);
            canvas.focus({ preventScroll: true });
        }
        else if (key === 'enter' && event.target === findText) finder.moveFind(event.shiftKey ? -1 : 1);
        else if (event.target instanceof HTMLTextAreaElement) {
            if (key === 'escape') canvas.focus();
            else return;
        } else if (event.target instanceof HTMLSelectElement || event.target instanceof HTMLInputElement) return;
        else if (event.shiftKey && event.target.matches?.('.thumbnail') &&
            ['arrowup', 'arrowdown', 'arrowleft', 'arrowright'].includes(key)) {
            const source = [...rail.children].indexOf(event.target);
            thumbnailRail.moveSlide(source, source + (key === 'arrowup' || key === 'arrowleft' ? -1 : 1));
        }
        else if (!model.presenting && event.target.closest?.('.editor-toolbar, .masthead, .editor-zoom') &&
            (key.startsWith('arrow') || ['home', 'end', 'pageup', 'pagedown'].includes(key))) return;
        else if (objectKey(event, key)) { /* The selected object handled the key. */ }
        else if (model.presenting && key === 'tab' && event.shiftKey && target === canvas) byId('exit').focus();
        else if (model.presenting && key === 'escape') slideShow.exitPresentation();
        else if (['arrowleft', 'arrowup', 'pageup'].includes(key)) selectSlide(model.index - 1);
        else if (['arrowright', 'arrowdown', 'pagedown'].includes(key) ||
            (model.presenting && key === ' ' && !(event.target instanceof HTMLButtonElement))) selectSlide(model.index + 1);
        else if (key === 'home') selectSlide(0);
        else if (key === 'end') selectSlide(model.deck.slides.length - 1);
        else return;
        event.preventDefault();
    });
}
