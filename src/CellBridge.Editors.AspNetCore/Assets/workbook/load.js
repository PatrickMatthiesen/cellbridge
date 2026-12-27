import { mountDiscussions } from '../discussions.js';
import { canRenameHeader, worksheetDialogOpen } from './actions.js';
import { address } from './addresses.js';
import { resetPendingCalculation } from './calculation.js';
import { renderCharts } from './charts.js';
import { updateControls } from './controls.js';
import { dirty, setNotice } from './draft.js';
import { workbookDraft } from './persistent-draft.js';
import {
    alignments, colorTools, element, filterDialog, findBar, fontInputs, grid, nameBox, numberFormat,
    placeholder, retry, sheetNameForm, structureOpen, tabs, toolbar
} from './elements.js';
import { hasFormulaOutput, readOnlyCell } from './entries.js';
import { refreshFilter } from './filter-view.js';
import { indexMatches } from './find-index.js';
import { worksheetContextAnchor } from './grid-view.js';
import { indexWorkbook } from './index-workbook.js';
import { appearanceIdAt, conditionalStats, paintGridlines, paintRowLabels, renderedRows, updateRenderedCell } from './paint.js';
import { configureStructure } from './panels.js';
import { workbookPresence } from './presence.js';
import { renderedWindow } from './render.js';
import { session } from './session.js';
import { refreshSheet } from './sheets.js';
import { authoring, cursor, gesture, inputState, model, redo, submission, transfer, undo } from './state.js';
import { showStructureMessage } from './structure-draft.js';

const { documentId, apiUrl } = document.body.dataset;

function canReuseViewport(data, worksheet, nameSave) {
    if (!worksheet || worksheet.name !== model.sheet?.name || !renderedWindow ||
        data.canEdit !== model.workbook.canEdit || data.canWrite !== model.workbook.canWrite ||
        data.sheets.length !== model.workbook.sheets.length ||
        data.sheets.some((sheet, index) => sheet.name !== model.workbook.sheets[index].name) ||
        gesture.dragging || gesture.fillDrag || gesture.axisResize || worksheetContextAnchor ||
        (!nameSave && worksheetDialogOpen())) return false;
    const previous = model.sheet;
    const { appearances: oldStyles, namedRanges: oldNames, localNamedRanges: oldLocalNames,
        ...oldLayout } = previous.layout ?? {};
    const { appearances: newStyles, namedRanges: newNames, localNamedRanges: newLocalNames,
        ...newLayout } = worksheet.layout ?? {};
    if (previous.readOnly !== worksheet.readOnly || previous.date1904 !== worksheet.date1904 ||
        (!nameSave && (JSON.stringify(oldNames) !== JSON.stringify(newNames) ||
            JSON.stringify(oldLocalNames) !== JSON.stringify(newLocalNames))) ||
        JSON.stringify(oldLayout) !== JSON.stringify(newLayout) ||
        JSON.stringify(previous.readOnlyRows) !== JSON.stringify(worksheet.readOnlyRows) ||
        JSON.stringify([...previous.links]) !== JSON.stringify([...worksheet.links]) ||
        previous.notes.size !== worksheet.notes.size ||
        JSON.stringify([...previous.internalLinks]) !== JSON.stringify([...worksheet.internalLinks])) return false;
    // The marker needs rebuilding only if a note appears or disappears.
    for (const key of previous.notes.keys()) if (!worksheet.notes.has(key)) return false;

    // Input navigation includes offscreen cells and depends on their presence and editability.
    if (nameSave && worksheet.validations.length) {
        if (previous.cells.size !== worksheet.cells.size) return false;
        for (const [key, cell] of previous.cells) {
            const next = worksheet.cells.get(key);
            if (!next || cell.readOnly !== next.readOnly || hasFormulaOutput(cell) !== hasFormulaOutput(next)) return false;
        }
    }

    // Name edits can reuse cells with unchanged appearances. A cell save can
    // also change formatting that updateCellContent knows how to repaint.
    const signatures = new Map();
    function signature(style) {
        if (!style) return '';
        if (!signatures.has(style)) {
            const { top, right, bottom, left, indent } = style;
            signatures.set(style, JSON.stringify(nameSave ? style : [top, right, bottom, left, indent]));
        }
        return signatures.get(style);
    }
    if (signature(oldStyles?.[0]) !== signature(newStyles?.[0])) return false;
    const sameAppearance = (row, column, key = address({ row, column })) =>
        signature(oldStyles?.[appearanceIdAt(previous, key, row, column)]) ===
        signature(newStyles?.[appearanceIdAt(worksheet, key, row, column)]);
    for (const [row, { cells, merges }] of renderedRows) {
        for (const [column, cell] of cells) {
            const key = address({ row, column });
            if (!sameAppearance(row, column, key) ||
                cell.hasAttribute('aria-readonly') !== Boolean(readOnlyCell(worksheet, key) && !canRenameHeader(worksheet, key))) return false;
        }
        for (const { anchor, right, bottom } of merges) {
            if (!sameAppearance(row, right) || !sameAppearance(bottom, anchor.column)) return false;
        }
    }
    return true;
}

function refreshSavedCells() {
    conditionalStats.clear();
    indexMatches();
    for (const [row, rendered] of renderedRows) {
        let changed = false;
        for (const [column, cell] of rendered.cells) {
            if (updateRenderedCell(cell, address({ row, column }), row, column)) changed = true;
        }
        if (changed) paintRowLabels(rendered);
    }
    paintGridlines();
    renderCharts();
}

export function showWorkbook(data, { ownCellSave = false, nameSave = false, view } = {}) {
    const name = view?.sheet ?? model.sheet?.name;
    const worksheet = data.sheets.find(worksheet => worksheet.name === name) ?? data.sheets[0];
    const reuse = (ownCellSave || nameSave) && canReuseViewport(data, worksheet, nameSave);
    if ((!ownCellSave && !(nameSave && reuse)) || worksheet?.name !== model.sheet?.name) {
        cursor.filterView = undefined;
        if (filterDialog.open) filterDialog.close();
    }
    if (reuse) {
        worksheet.merges = model.sheet.merges;
        worksheet.validations = model.sheet.validations;
    }
    model.peerRefreshPending = false;
    model.workbook = data;
    resetPendingCalculation();
    model.sheet = worksheet;
    if (view) {
        cursor.active = view.active ?? { row: 0, column: 0 };
        cursor.end = view.end ?? cursor.active;
        grid.scrollTo(view.left ?? 0, view.top ?? 0);
        cursor.selectedChart = undefined;
    }
    const heading = element('workbook-name');
    if (!reuse || heading.textContent !== data.name) {
        heading.textContent = data.name;
        heading.title = data.name;
        document.title = data.name + ' · CellBridge';
    }
    if (reuse && !nameSave) refreshSavedCells();
    else refreshSheet(reuse ? refreshSavedCells : undefined);
    refreshFilter();
}

export function readWorkbook(signal) {
    return model.client.read(signal).then(indexWorkbook);
}

function busyForPeerRefresh() {
    const focused = document.activeElement;
    return Boolean(inputState.edit || authoring.applying || worksheetDialogOpen() || element('print-preview') ||
        !sheetNameForm.hidden || submission.changes || submission.conflictRequiresReload || session.recoveryMessage ||
        gesture.dragging || gesture.fillDrag || gesture.axisResize || cursor.extending || focused === nameBox || findBar.contains(focused) ||
        element('format-tools').contains(focused) || Object.values(fontInputs).includes(focused) ||
        Object.values(alignments).includes(focused) || focused === numberFormat ||
        toolbar.querySelector('[aria-haspopup="menu"][aria-expanded="true"]') || colorTools.some(tool => tool.input === focused));
}

function installPeerWorkbook(data) {
    const focused = document.activeElement;
    const focusedTab = tabs.contains(focused) ? focused.textContent : null;
    if (model.sheet && !data.sheets.some(worksheet => worksheet.name === model.sheet.name)) {
        cursor.active = { row: 0, column: 0 };
        cursor.end = cursor.active;
        grid.scrollTo(0, 0);
    }
    undo.length = redo.length = 0;
    transfer.copiedRange = undefined;
    showWorkbook(data);
    updateControls();
    if (focusedTab && !focused.isConnected) {
        const replacement = [...tabs.children].find(button => button.textContent === focusedTab);
        (replacement ?? (model.sheet ? grid : null))?.focus({ preventScroll: true });
    }
}

export async function load() {
    model.loadFailed = false;
    setNotice();
    updateControls();
    placeholder.textContent = 'Loading worksheet…';
    try {
        if (!documentId || !apiUrl) throw new Error('Open a workbook from the library.');
        model.client = new WorkbookClient(documentId, apiUrl);
        const data = await readWorkbook();
        const firstLoad = !model.workbook;
        showWorkbook(data);
        mountDiscussions({
            snapshot: () => model.workbook,
            readSelection() {
                if (dirty() || session.draftDirty || inputState.edit || model.loadFailed) return null;
                const range = workbookPresence.read();
                if (!range) return null;
                return {
                    location: { endRow: range.row, endColumn: range.column, ...range },
                    label: workbookPresence.describe(range),
                };
            },
            jumpTo: workbookPresence.jump,
        });
        if (document.body.dataset.previewRevision) document.dispatchEvent(new Event('editor-version-ready'));
        if (firstLoad && data.presenceScope) {
            session.collaborate({
                presence: workbookPresence,
                draft: workbookDraft,
                snapshot: () => model.workbook,
                busy: busyForPeerRefresh,
                load: readWorkbook,
                install: installPeerWorkbook,
                onPeerChange: pending => {
                    if (model.peerRefreshPending === pending) return;
                    model.peerRefreshPending = pending;
                    if (pending && structureOpen() && authoring.target?.chartTarget) {
                        authoring.stale = true;
                        showStructureMessage('The workbook changed. Close this panel and select the chart again.');
                        configureStructure();
                    }
                    updateControls();
                }
            });
        }
    } catch (error) {
        model.loadFailed = true;
        placeholder.textContent = 'Workbook unavailable';
        setNotice(error.message);
    }
    updateControls();
}

export function bindRetry() {
    retry.addEventListener('click', load);
}
