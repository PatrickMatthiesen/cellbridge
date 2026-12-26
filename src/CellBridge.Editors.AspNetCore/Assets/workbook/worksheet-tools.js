import {
    canOpenWorksheetAction, internalLinkKeys, linkShortcut, panelReview, selectedHyperlink, selectionTarget,
    worksheetActionAvailable
} from './actions.js';
import { address, parseAddress, positionFromCell, rangeAddress, rangeLabel } from './addresses.js';
import { openSelectedChartCommand } from './charts.js';
import { updateValueBar } from './controls.js';
import {
    chartTools, element, followSheetLink, freezeFirstColumn, freezeFirstRow, freezePanes, hyperlinkAddress,
    hyperlinkButton, namesButton, noteButton, noteText, openInternalLink, rangeAddressInput, rangeName,
    removeAutoFilter, removeDropdown, removeHyperlink, removeNote, removeValidation, rows, setAutoFilter,
    structureApply, structureDialog, structureForm, structureOpen, structureShortcuts, toggleGridlines, toolbar,
    unfreezePanes
} from './elements.js';
import { finishSelectionEdit } from './formulas.js';
import { bounds } from './geometry.js';
import { paintRowLabels, renderedRows } from './paint.js';
import { followInternalLink } from './sheets.js';
import { authoring, cursor, inputState, model, submission } from './state.js';
import { openStructure, startStructure } from './structure.js';
import { structureFieldsChanged } from './structure-draft.js';
import { runStructure } from './structure-save.js';

function updateLinkShortcut() {
    const { label, aria } = linkShortcut();
    element('hyperlink-shortcut').textContent = label;
    hyperlinkButton.setAttribute('aria-keyshortcuts', aria);
    hyperlinkButton.title = hyperlinkButton.getAttribute('aria-label') + ' (' + label + ')';
    const linkedRows = new Set();
    for (const cell of rows.querySelectorAll('.external-link, .internal-link')) {
        const internal = model.sheet.internalLinks.get(address(positionFromCell(cell)));
        const keys = internal ? internalLinkKeys(internal) : aria;
        cell.setAttribute('aria-keyshortcuts', keys + (cell.classList.contains('has-note') ? ' Shift+F2' : ''));
        linkedRows.add(Number(cell.dataset.row));
    }
    for (const row of linkedRows) paintRowLabels(renderedRows.get(row));
    if (!inputState.edit && (model.sheet?.links.has(address(cursor.active)) || model.sheet?.internalLinks.has(address(cursor.active)))) updateValueBar();
}

function ribbonAnchor(button) {
    return window.CellBridgeRibbon?.anchor(button) ?? button;
}

function changeView(button, kind, range) {
    if (button.disabled || button.hidden || button.closest('.editor-tool-panel[hidden]') || !canOpenWorksheetAction() || !finishSelectionEdit()) return;
    void runStructure({ kind, sheet: model.sheet.name, range });
}

export function bindWorksheetTools() {
    document.addEventListener('editorcommandschemechange', updateLinkShortcut);
    updateLinkShortcut();

    freezePanes.addEventListener('click', () => changeView(freezePanes, 'freezePanes', address(cursor.active)));
    freezeFirstRow.addEventListener('click', () => changeView(freezeFirstRow, 'freezePanes', 'A2'));
    freezeFirstColumn.addEventListener('click', () => changeView(freezeFirstColumn, 'freezePanes', 'B1'));
    unfreezePanes.addEventListener('click', () => changeView(unfreezePanes, 'freezePanes', 'A1'));
    toggleGridlines.addEventListener('change', () => {
        // This preference is saved with the workbook. Reflect only the server's
        // accepted layout if a save fails or editing is currently blocked.
        const kind = toggleGridlines.checked ? 'showGridlines' : 'hideGridlines';
        toggleGridlines.checked = model.sheet?.layout?.showGridLines !== false;
        changeView(toggleGridlines, kind, 'A1');
    });
    setAutoFilter.addEventListener('click', () => changeView(setAutoFilter, 'setAutoFilter', rangeLabel(bounds())));
    const clearFilters = element('clear-auto-filter-criteria');
    clearFilters.addEventListener('click', () => {
        if (model.sheet?.autoFilter) changeView(clearFilters, 'clearAutoFilterCriteria', rangeLabel(model.sheet.autoFilter));
    });
    removeAutoFilter.addEventListener('click', () => {
        if (model.sheet?.autoFilter) changeView(removeAutoFilter, 'removeAutoFilter', rangeLabel(model.sheet.autoFilter));
    });

    for (const button of structureShortcuts) {
        button.addEventListener('click', () => {
            const kind = button.dataset.structureCommand;
            if (button.disabled || button.hidden || button.closest('.editor-tool-panel[hidden]')) return;
            const panel = button.closest('.editor-tool-panel');
            const anchor = panel ? toolbar.querySelector('[aria-controls="' + panel.id + '"]') : ribbonAnchor(button);
            if (panel) anchor.setAttribute('aria-expanded', 'false');
            if (chartTools.contains(button)) openSelectedChartCommand(kind, undefined, anchor);
            else startStructure(kind, selectionTarget(), anchor);
        });
    }
    namesButton.addEventListener('click', () => openStructure('defineName', selectionTarget(), { anchor: ribbonAnchor(namesButton) }));
    for (const input of [rangeName, rangeAddressInput]) {
        input.addEventListener('keydown', event => {
            if (event.key !== 'Enter' || event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
            event.preventDefault();
            if (!event.repeat && !structureApply.disabled) structureForm.requestSubmit(structureApply);
        });
    }
    for (const [button, tool] of [[removeDropdown, 'Dropdown'], [removeValidation, 'Validation']]) {
        button.addEventListener('click', () => {
            if (!structureOpen() || authoring.target.kind !== 'set' + tool || !authoring.target.rule ||
                button.disabled || panelReview(authoring.target) || submission.changes) return;
            const { first, last, sheet } = authoring.target;
            void runStructure({ kind: 'remove' + tool, sheet, range: rangeAddress(first, last) }, { fromForm: true });
        });
    }
    followSheetLink.addEventListener('click', () => {
        const link = selectedHyperlink()?.internal;
        if (link && !followSheetLink.hidden && worksheetActionAvailable()) followInternalLink(link);
    });
    hyperlinkButton.addEventListener('click', () => openStructure('setHyperlink', selectionTarget(), { anchor: ribbonAnchor(hyperlinkButton) }));
    hyperlinkAddress.addEventListener('change', () => {
        const position = parseAddress(hyperlinkAddress.value);
        if (position) hyperlinkAddress.value = address(position);
    });
    noteButton.addEventListener('click', () => openStructure('setNote'));
    noteText.addEventListener('keydown', event => {
        if (event.key !== 'Enter' || !(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey || event.isComposing) return;
        event.preventDefault();
        if (!event.repeat && !noteText.readOnly && !structureApply.disabled) structureForm.requestSubmit(structureApply);
    });
    removeNote.addEventListener('click', () => {
        if (!structureDialog.open || !authoring.target.note?.editable || !authoring.target.note.text ||
            removeNote.disabled || panelReview(authoring.target) || submission.changes) return;
        void runStructure({ kind: 'removeNote', sheet: authoring.target.sheet, range: authoring.target.note.range }, { fromForm: true });
    });
    openInternalLink.addEventListener('click', () => {
        const link = authoring.target?.link?.internal;
        if (!structureDialog.open || !link || openInternalLink.disabled || panelReview(authoring.target) ||
            structureFieldsChanged() || authoring.applying) return;
        structureDialog.close();
        followInternalLink(link);
    });
    removeHyperlink.addEventListener('click', () => {
        const link = authoring.target?.link;
        if (!structureDialog.open || !link?.editable || !(link.url || link.internal) ||
            removeHyperlink.disabled || panelReview(authoring.target) || structureFieldsChanged() || submission.changes) return;
        const kind = link.internal ? 'removeInternalLink' : 'removeHyperlink';
        void runStructure({ kind, sheet: authoring.target.sheet, range: link.range }, { fromForm: true });
    });
}
