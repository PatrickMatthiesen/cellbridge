import { drafts } from './access.js';
import { cellEdit, chrome, controls, review, statusBar } from './controls.js';
import { view } from './session.js';

function navigationHeight() {
    return !controls.outline.hidden && getComputedStyle(controls.outline).position === 'fixed' ? controls.outline.offsetHeight : 0;
}

export function editorScrollInsets() {
    const top = chrome.offsetHeight + navigationHeight() + 10;
    const bottom = statusBar.offsetHeight + 8 +
        (!review.panel.hidden && getComputedStyle(review.panel).position === 'fixed' ? review.panel.offsetHeight : 0);
    return {
        scrollThreshold: { top, bottom, left: 0, right: 0 },
        scrollMargin: { top, bottom: bottom + 4, left: 5, right: 5 },
    };
}

export function bindCellLayout() {
    window.addEventListener('scroll', positionCellActions, true);
    window.addEventListener('resize', positionCellActions);
    window.visualViewport?.addEventListener('scroll', positionCellActions);
    window.visualViewport?.addEventListener('resize', positionCellActions);
    const editorInsets = new ResizeObserver(() => {
        document.documentElement.style.setProperty('--chrome-height', `${chrome.offsetHeight}px`);
        document.documentElement.style.setProperty('--word-navigation-height', `${navigationHeight()}px`);
        document.documentElement.style.setProperty('--review-panel-height', `${review.panel.offsetHeight}px`);
        view?.setProps(editorScrollInsets());
        positionCellActions();
    });
    for (const element of [chrome, statusBar, review.panel, controls.outline]) editorInsets.observe(element);
    new ResizeObserver(updateCellActionHeight).observe(cellEdit.actions);
    new ResizeObserver(() => {
        if (drafts.object?.kind === 'text' && !drafts.object.rich) resizeCellEditor(drafts.object);
    }).observe(cellEdit.form);
}

export function updateCellActionHeight() {
    const height = cellEdit.actions.offsetHeight;
    if (height) document.documentElement.style.setProperty('--word-cell-actions-height', `${height}px`);
}

export function positionCellActions() {
    if (drafts.object?.kind !== 'text') return;
    const viewport = window.visualViewport;
    if (!viewport) return;
    const { style } = cellEdit.actions;
    const bottom = document.documentElement.clientHeight - viewport.offsetTop - viewport.height;
    style.setProperty('--word-cell-viewport-bottom', `${Math.max(0, bottom)}px`);
    style.setProperty('--word-cell-viewport-left', `${viewport.offsetLeft}px`);
    style.setProperty('--word-cell-viewport-width', `${viewport.width}px`);
}

export function resizeCellEditor(pending) {
    const { input } = cellEdit;
    const { clientWidth, value } = input;
    if (clientWidth === pending.inputWidth && value === pending.inputValue) return;
    pending.inputWidth = clientWidth;
    pending.inputValue = value;
    const originalHeight = clientWidth === pending.originalWidth ? pending.originalHeight : 0;
    if (originalHeight && value === pending.initial.text) {
        input.style.height = `${originalHeight}px`;
        return;
    }
    const style = getComputedStyle(input);
    const border = (parseFloat(style.borderTopWidth) || 0) + (parseFloat(style.borderBottomWidth) || 0);
    input.style.height = '0px';
    const height = Math.max(originalHeight, input.scrollHeight + border);
    input.style.height = height ? `${height}px` : '';
}
