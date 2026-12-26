import { canAuthorStructure, canOpenContextMenu, isContextMenuKey } from './actions.js';
import { columnCount, columnName, columnNames, rowCount } from './addresses.js';
import { element, filterDialog, grid } from './elements.js';
import {
    frozenColumns, frozenRows, hasVisibleSelection, headerWidth, leftOf, measurePanes, measureSheet, topOf, widthOf
} from './geometry.js';
import { updateInputNavigation } from './inputs.js';
import { renderedCell, renderedRows } from './paint.js';
import { cursor, gesture, model } from './state.js';

let commands;

export let columnHeaders;
const sheet = element('sheet');
const headers = element('column-headers');

export let worksheetContextAnchor;

let contextHeaderButtons = [];

export function sizePanes(force = false) {
    if (!measurePanes(force)) return false;
    const row = frozenRows;
    const column = frozenColumns;
    sheet.classList.toggle('has-panes', Boolean(row || column));
    columnHeaders.forEach((header, index) => {
        header.classList.toggle('frozen-column', index < column);
        header.style.left = index < column ? leftOf(index) + 'px' : '';
    });
    return true;
}

export function sizeSheet() {
    cancelAxisResize();
    measureSheet();
    const layout = model.sheet?.layout;
    updateInputNavigation();
    sheet.style.width = leftOf(columnCount) + 'px';
    sheet.style.height = topOf(rowCount) + 'px';
    sheet.classList.toggle('no-grid-lines', layout?.showGridLines === false);
    sizePanes(true);
    commands.renderCharts();
    columnHeaders.forEach((header, column) => {
        header.hidden = widthOf(column) === 0;
        header.style.flexBasis = widthOf(column) + 'px';
    });
}

export function gridItem(className, role, text = '') {
    const item = document.createElement('div');
    item.className = className;
    item.setAttribute('role', role);
    item.textContent = text;
    return item;
}

export function axisHeader(axis, index) {
    const isRow = axis === 'row';
    const label = isRow ? String(index + 1) : columnName(index);
    const header = gridItem(axis + '-header', axis + 'header');
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'axis-actions';
    button.tabIndex = -1;
    button.textContent = label;
    button.title = (isRow ? 'Row ' : 'Column ') + label + ' actions';
    button.setAttribute('aria-label', button.title);
    button.setAttribute('aria-haspopup', 'menu');
    button.setAttribute('aria-expanded', 'false');
    button.addEventListener('click', event => {
        if (worksheetContextAnchor === button) closeWorksheetContextMenu();
        else commands.openAxisContextMenu(axis, index, button, event);
    });
    const divider = document.createElement('span');
    divider.className = 'axis-divider';
    divider.title = 'Drag to resize or double-click to fit ' + axis + ' to contents';
    divider.dataset.axis = axis;
    divider.dataset.index = index;
    divider.setAttribute('aria-hidden', 'true');
    divider.addEventListener('pointerdown', event => commands.startAxisResize(event, axis, index));
    divider.addEventListener('contextmenu', event => event.stopPropagation());
    header.append(button, divider);
    header.addEventListener('contextmenu', event => {
        commands.openAxisContextMenu(axis, index, button, event);
    });
    button.addEventListener('keydown', event => {
        if (isContextMenuKey(event)) commands.openAxisContextMenu(axis, index, button, event);
    });
    button.setAttribute('aria-keyshortcuts', 'Shift+F10 ContextMenu');
    return header;
}

export const resizePreview = document.createElement('div');
resizePreview.className = 'axis-resize-preview';
resizePreview.setAttribute('aria-hidden', 'true');
resizePreview.hidden = true;

export const resizeLabel = document.createElement('span');
resizePreview.append(resizeLabel);
grid.append(resizePreview);

export function cancelAxisResize() {
    if (!gesture.axisResize) return;
    const { pointerId } = gesture.axisResize;
    gesture.axisResize = undefined;
    resizePreview.hidden = true;
    grid.removeAttribute('data-axis-resize');
    if (grid.hasPointerCapture(pointerId)) grid.releasePointerCapture(pointerId);
}

export function filterArrow(column) {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'filter-arrow';
    button.tabIndex = -1;
    const active = model.sheet.layout.autoFilterCriteria?.some(filter => filter.column === column + 1);
    button.classList.toggle('is-filtered', Boolean(active));
    button.title = 'Filter column ' + columnName(column) + (active ? ' · Saved filter active' : '') + ' (Alt+↓)';
    button.setAttribute('aria-label', button.title);
    button.setAttribute('aria-haspopup', 'dialog');
    button.setAttribute('aria-controls', filterDialog.id);
    button.setAttribute('aria-keyshortcuts', 'Alt+ArrowDown');
    // Leave the selection and any linked header alone when opening the menu.
    button.addEventListener('pointerdown', event => event.stopPropagation());
    button.addEventListener('mousedown', event => {
        event.preventDefault();
        event.stopPropagation();
    });
    button.addEventListener('dblclick', event => event.stopPropagation());
    button.addEventListener('click', event => {
        event.stopPropagation();
        commands.openFilter(button, column);
    });
    return button;
}

export function updateContextHeaderStops() {
    const buttons = headerWidth && window.CellBridgeMenu && canAuthorStructure() && hasVisibleSelection()
        ? [columnHeaders[cursor.active.column], renderedRows.get(cursor.active.row)?.header]
            .map(header => header?.querySelector('button')).filter(Boolean)
        : [];
    for (const button of contextHeaderButtons) {
        if (!buttons.includes(button)) button.tabIndex = -1;
    }
    for (const button of buttons) {
        if (button.tabIndex !== 0) button.tabIndex = 0;
    }
    contextHeaderButtons = buttons;
}

export function closeWorksheetContextMenu() {
    if (worksheetContextAnchor) window.CellBridgeMenu.close(true);
}

export function openWorksheetContextMenu(anchor, label, items, event) {
    const worksheet = model.sheet;
    const menu = window.CellBridgeMenu;
    const header = anchor.classList.contains('axis-actions');
    menu.open({
        anchor, label, event,
        items: items.map(item => item && {
            ...item,
            run() {
                if (anchor.isConnected && model.sheet === worksheet && canOpenContextMenu(anchor)) item.run(anchor);
            }
        }),
        onClose() {
            worksheetContextAnchor = undefined;
            if (header) anchor.setAttribute('aria-expanded', 'false');
            // The grid owns navigation through aria-activedescendant.
            if (anchor.classList.contains('cell') && document.activeElement === anchor) grid.focus({ preventScroll: true });
        }
    });
    worksheetContextAnchor = menu.isOpen ? anchor : undefined;
    if (header && worksheetContextAnchor) anchor.setAttribute('aria-expanded', 'true');
}

export function visibleRangeRect(first, last) {
    const start = renderedCell(first)?.getBoundingClientRect();
    const end = renderedCell(last)?.getBoundingClientRect();
    if (!start || !end) return renderedCell(cursor.active)?.getBoundingClientRect();
    return { left: start.left, top: start.top, right: end.right, bottom: end.bottom };
}

export function initializeGrid(handlers) {
    commands = handlers;
    const corner = gridItem('corner', 'columnheader');

    corner.setAttribute('aria-label', 'Row numbers');
    corner.setAttribute('aria-colindex', '1');
    headers.append(corner);
    columnHeaders = columnNames.map((_, column) => {
        const header = axisHeader('column', column);
        header.setAttribute('aria-colindex', column + 2);
        headers.append(header);
        return header;
    });

    sizeSheet();
}
