import { selectChart } from './charts.js';
import { updateDataControls, updateSelectionDetails, updateValueBar } from './controls.js';
import { element, extendButton, extendViewButton, fillPreview, grid } from './elements.js';
import { anchorAt, cellVisible, hasVisibleSelection } from './geometry.js';
import { closeWorksheetContextMenu } from './grid-view.js';
import { refreshPanelTarget } from './panels.js';
import { renderSelection, reveal, updateActiveDescendant } from './render.js';
import { formulaHelp } from './session.js';
import { cursor, gesture, inputState, transfer } from './state.js';

export function select(position, extend = false, scroll = true) {
    position = anchorAt(position);
    if (!cellVisible(position)) return;
    if (cursor.selectedChart) selectChart();
    cursor.end = position;
    if (!extend || !hasVisibleSelection()) cursor.active = position;
    showSelection(scroll ? position : null);
}

export function showSelection(position) {
    formulaHelp?.closePanel();
    refreshPanelTarget();
    transfer.pasteTextTarget = undefined;
    closeWorksheetContextMenu();
    cancelFillDrag();
    setExtending(false);
    if (position) reveal(position);
    renderSelection();
    updateActiveDescendant();
    updateValueBar();
}

export function setExtending(enabled) {
    if (cursor.extending === enabled) return;
    cursor.extending = enabled;
    extendButton.setAttribute('aria-pressed', enabled);
    extendViewButton.setAttribute('aria-pressed', enabled);
    element('extend-help').hidden = !enabled;
}

export function finishDrag() {
    inputState.referenceDrag = undefined;
    if (!gesture.dragging) return;
    gesture.dragging = false;
    updateSelectionDetails();
    updateDataControls();
}

export function cancelFillDrag(event) {
    if (!gesture.fillDrag || (event?.pointerId != null && event.pointerId !== gesture.fillDrag.pointerId)) return;
    const { pointerId, frame } = gesture.fillDrag;
    gesture.fillDrag = undefined;
    if (frame != null) cancelAnimationFrame(frame);
    fillPreview.hidden = true;
    grid.classList.remove('is-filling');
    if (grid.hasPointerCapture(pointerId)) grid.releasePointerCapture(pointerId);
}
