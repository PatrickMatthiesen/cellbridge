import { cellAt } from './cell-range.js';
import { canvas, fields, objectSelectionCount, objects } from './dom.js';
import { pictureDraftDirty } from './drafts.js';
import { layoutFrame, svgElement } from './drawing.js';
import { updateFormatControls } from './formatting.js';
import { selectionBounds } from './geometry.js';
import { mayAuthor } from './guards.js';
import {
    canAddShapeText, canChangeTableLayout, canCopyObject, canEditGradient, canEditPicture, canFlip,
    canSelectTogether, canStyleLine, canTransform, objectSelectionLimit, objectSelectionModifier,
} from './shapes.js';
import { drafts, interaction, saveState, selection } from './state.js';
import { updateDraftWarning } from './status.js';

export function createObjectEditor({ gestures, pictures, runEdit, textEditor, updateAuthoringControls }) {
    let pointerDownOnCanvas = false;

    function attachObject(box, shape, duplicateIds, number) {
        if (shape.id <= 0 || shape.table?.canEdit === false || duplicateIds.has(shape.id) ||
            shape.groupPath && !shape.table?.canEdit && !shape.groupTransform?.canMove && !shape.groupTransform?.canResize &&
            !canAddShapeText(shape) && shape.canEditTextBox !== true && !canEditGradient(shape) && !canFlip(shape)) return;
        const line = shape.drawing?.geometry === 'line';
        const label = shape.chart ? 'Chart' : shape.table ? 'Table' : line ? 'Line' :
            shape.drawing?.image != null ? 'Picture' : 'Shape';
        if (line) box.classList.add('shape-line');
        box.classList.add('selectable');
        if (!canTransform(shape, 'move')) box.classList.add('fixed-position');
        if (!line && canTransform(shape, 'move') && (shape.table || shape.paragraphs.length)) box.classList.add('movable');
        box.tabIndex = 0;
        box.setAttribute('aria-label', `${label} ${number + 1}`);
        if (shape.table?.textOnly && !canChangeTableLayout(shape)) {
            box.classList.add('text-only-table');
            box.setAttribute('aria-describedby', 'table-text-only');
        }
        const shortcuts = ['ContextMenu', 'Shift+F10'];
        if (canAddShapeText(shape)) {
            shortcuts.push('Enter');
            box.title = 'Double-click or start typing to add text.';
            box.addEventListener('dblclick', event => {
                if (!event.target.closest('textarea') && !objectSelectionModifier(event, shape)) textEditor.beginShapeText(shape);
            });
        }
        if (canStyleLine(shape)) {
            shortcuts.push('Enter');
            box.title = 'Press Enter to edit line style.';
        }
        if (canEditPicture(shape)) {
            shortcuts.push('Enter');
            box.title = 'Press Enter for picture tools.';
        }
        if (canCopyObject(shape)) shortcuts.push('Control+c', 'Meta+c', 'Control+d', 'Meta+d');
        if (canSelectTogether(shape)) {
            box.setAttribute('aria-describedby', 'object-selection-hint');
            shortcuts.push('Shift+Space');
        }
        box.setAttribute('aria-keyshortcuts', shortcuts.join(' '));
        objects.set(shape, box);
        box.addEventListener('focusin', event => {
            if (saveState.authoring || event.target.closest('td, button')) return;
            if (event.target === box) {
                // Tab can reach a different object before Shift+Space adds it.
                if (!selection.objects.length) selectObject(shape);
                textEditor.selectParagraph(undefined);
            } else if (selection.objects.length <= 1) selectObject(shape);
        });
        box.addEventListener('pointerdown', event => {
            if (event.target === drafts.cell?.field || event.target.closest('button')) return;
            if (event.button === 0 && objectSelectionModifier(event, shape)) {
                event.preventDefault();
                return;
            }
            if (event.target.closest('textarea, td') && !(selection.objects.length > 1 && selection.objects.includes(shape))) return;
            gestures.startGesture(event, shape);
        });
        box.addEventListener('click', event => {
            if (saveState.authoring || event.target.closest('td, button')) return;
            if (objectSelectionModifier(event, shape)) {
                toggleObject(shape);
                return;
            }
            selectObject(shape);
            const field = event.target.closest('textarea');
            (field || box).focus({ preventScroll: true });
        });
    }

    const directions = {
        nw: 'top left', n: 'top', ne: 'top right', e: 'right',
        se: 'bottom right', s: 'bottom', sw: 'bottom left', w: 'left',
    };

    function toggleObject(shape) {
        if (!mayAuthor() || interaction.composingField || interaction.gesture || !canSelectTogether(shape)) return;
        const next = selection.objects.includes(shape) ? selection.objects.filter(object => object !== shape) :
            [...selection.objects.filter(canSelectTogether), shape];
        if (next.length > objectSelectionLimit) {
            objectSelectionCount.textContent = `Select up to ${objectSelectionLimit} objects`;
            return;
        }
        objects.get(shape).focus({ preventScroll: true });
        selectObjects(next);
    }

    function selectObject(shape) {
        selectObjects(shape ? [shape] : []);
    }

    function selectObjects(shapes) {
        if (shapes.length === selection.objects.length && shapes.every((shape, i) => shape === selection.objects[i])) return;
        if (drafts.picture && !drafts.picture.saving && !pictureDraftDirty()) pictures.closePictureEdit(false);
        if (drafts.picture?.drag) {
            drafts.picture.crop = drafts.picture.drag.initial;
            drafts.picture.drag = undefined;
            updateDraftWarning();
        }
        gestures.cancelGesture();
        interaction.cornerDrag?.cancel();
        const wasMultiple = selection.objects.length > 1;
        for (const shape of selection.objects) {
            const box = objects.get(shape);
            box.removeAttribute('data-selected');
            box.removeAttribute('data-multi-selected');
        }
        selection.frame?.remove();
        selection.frame = undefined;
        selection.objects = shapes;
        const multiple = shapes.length > 1;
        selection.shape = multiple ? undefined : shapes[0];
        const hadCell = Boolean(selection.cell);
        selection.cell = selection.anchor = undefined;
        if (multiple !== wasMultiple) {
            for (const field of fields.values()) {
                field.readOnly = multiple || Boolean(saveState.authoring);
                field.tabIndex = multiple ? -1 : 0;
            }
        }
        if (selection.paragraph && !selection.shape?.paragraphs.includes(selection.paragraph)) textEditor.selectParagraph(undefined);
        if (shapes.length) {
            for (const shape of shapes) {
                objects.get(shape).dataset.selected = '';
                objects.get(shape).toggleAttribute('data-multi-selected', multiple);
                if (multiple) {
                    for (const cell of objects.get(shape).querySelectorAll('[data-cell-selected]'))
                        cell.removeAttribute('data-cell-selected');
                }
            }
            selection.frame = document.createElement('div');
            selection.frame.className = 'object-frame';
            selection.frame.toggleAttribute('data-multi', multiple);
            if (Number.isFinite(selection.shape?.drawing?.cornerRadius))
                selection.frame.append(cornerHandle(selection.shape));
            layoutFrame(multiple ? selectionBounds(shapes) : selection.shape);
            if (multiple) addHandle(shapes[0], 'move', 'Move selected objects');
            else if (canTransform(selection.shape, 'move')) addHandle(selection.shape, 'move', 'Move selected object');
            if (!multiple && canTransform(selection.shape, 'e')) {
                if (selection.shape.drawing?.geometry === 'line') {
                    // The frame rotates with the line. Account for reflected endpoints separately.
                    const { flipHorizontal, flipVertical } = selection.shape.drawing;
                    selection.frame.dataset.line = '';
                    addHandle(selection.shape, (flipVertical ? 's' : 'n') + (flipHorizontal ? 'e' : 'w'), 'Resize line start');
                    addHandle(selection.shape, (flipVertical ? 'n' : 's') + (flipHorizontal ? 'w' : 'e'), 'Resize line end');
                } else {
                    for (const [edge, name] of Object.entries(directions))
                        if (canTransform(selection.shape, edge)) addHandle(selection.shape, edge, 'Resize ' + name);
                }
            }
            if (!multiple && canTransform(selection.shape, 'rotate')) addHandle(selection.shape, 'rotate', 'Rotate object');
            canvas.append(selection.frame);
            if (selection.shape?.table?.canEdit) {
                const firstRow = selection.shape.table.rows.findIndex(row => row.cells.length > 0);
                const firstCell = selection.shape.table.rows[firstRow]?.cells[0];
                if (firstCell) selection.cell = selection.anchor = cellAt(firstRow, firstCell.column);
            }
        }
        updateAuthoringControls();
        if (hadCell || selection.cell) updateFormatControls(true);

        function addHandle(shape, edge, label) {
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'object-handle';
            button.dataset.handle = edge;
            button.setAttribute('aria-label', label);
            button.title = label + ' with the pointer or arrow keys';
            if (edge === 'move' || edge === 'rotate') {
                const rotate = edge === 'rotate';
                button.title += rotate ? '. Hold Shift for 15° steps. Click to turn 90° clockwise.'
                    : '. Hold Alt while dragging to bypass snapping.';
                const icon = svgElement('svg', { viewBox: '0 0 24 24', 'aria-hidden': 'true' });
                icon.append(svgElement('path', {
                    d: rotate ? 'M20 3v6h-6M20 9a8.5 8.5 0 1 0 .2 6'
                        : 'M12 2v20M2 12h20m-16-4-4 4 4 4m12-8 4 4-4 4M8 6l4-4 4 4m-8 12 4 4 4-4',
                }));
                button.append(icon);
                if (rotate) button.addEventListener('click', event => {
                    if (event.detail === 0) gestures.turnObject(shape, 90);
                });
            }
            button.addEventListener('pointerdown', event => gestures.startGesture(event, shape, edge));
            selection.frame.append(button);
        }
    }

    function cornerHandle(shape) {
        const slider = document.createElement('input');
        slider.type = 'range';
        slider.min = '0';
        slider.max = '50';
        slider.step = 'any';
        slider.value = shape.drawing.cornerRadius;
        slider.dataset.handle = 'radius';
        slider.setAttribute('aria-label', 'Corner radius');
        slider.title = 'Corner radius · Drag or use the arrow keys';
        const rect = objects.get(shape).querySelector('.shape-drawing > rect');
        const original = shape.drawing.cornerRadius;
        const preview = value => {
            slider.setAttribute('aria-valuetext', +value.toFixed(2) + '% of the shorter side');
            rect?.setAttribute('rx', Math.min(shape.width, shape.height) * value / 100);
        };
        preview(original);
        const stopDrag = () => {
            if (interaction.cornerDrag?.slider !== slider) return;
            interaction.cornerDrag.controller.abort();
            interaction.cornerDrag = undefined;
        };
        const reset = () => {
            stopDrag();
            slider.value = original;
            preview(original);
        };
        const commit = async () => {
            stopDrag();
            if (saveState.authoring || !slider.isConnected) return;
            const cornerRadius = +slider.valueAsNumber.toFixed(3);
            if (shape !== selection.shape || cornerRadius === original || !mayAuthor() ||
                !await runEdit({ kind: 'cornerRadius', shape: shape.id, cornerRadius })) reset();
        };
        slider.addEventListener('pointerdown', event => {
            if (event.button !== 0 || interaction.cornerDrag || !mayAuthor()) return;
            const controller = new AbortController();
            interaction.cornerDrag = { slider, controller, cancel: reset };
            const { signal } = controller;
            // Let the native range thumb own capture. A normal release can lose
            // capture before the browser dispatches change.
            const finish = next => {
                if (next.pointerId !== event.pointerId) return;
                if (next.type === 'pointerup') void commit();
                else reset();
            };
            for (const type of ['pointerup', 'pointercancel', 'lostpointercapture'])
                window.addEventListener(type, finish, { signal, capture: true });
            window.addEventListener('blur', reset, { signal });
            slider.addEventListener('blur', reset, { signal });
        });
        slider.addEventListener('input', () => preview(slider.valueAsNumber));
        slider.addEventListener('keydown', event => {
            if (event.key === 'Escape') {
                event.preventDefault();
                event.stopPropagation();
                reset();
                objects.get(shape)?.focus({ preventScroll: true });
            }
        });
        slider.addEventListener('change', commit);
        return slider;
    }

    canvas.addEventListener('focus', () => textEditor.selectParagraph(undefined));
    canvas.addEventListener('click', event => {
        // Inserting the handles on focus can change the eventual click target.
        if (event.target === canvas && event.detail > 0 && !pointerDownOnCanvas) return;
        if (event.target === canvas || event.target.matches('p')) textEditor.selectParagraph(undefined);
        const outsideObject = selection.objects.length > 1 && !event.target.closest('.selectable, .object-handle') &&
            !event.shiftKey && !event.ctrlKey && !event.metaKey;
        if ((event.target === canvas || outsideObject) && !saveState.authoring && !interaction.gesture) selectObject(undefined);
    });
    canvas.addEventListener('pointerdown', event => { pointerDownOnCanvas = event.target === canvas; });

    return { attachObject, toggleObject, selectObject, selectObjects };
}
