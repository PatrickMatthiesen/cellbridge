import { renderCharts } from './charts.js';
import { updateFindControls } from './controls.js';
import { updateCalculationStatus, updateSummary } from './display.js';
import { updateNotice, updateSaveStatus } from './draft.js';
import { originalEntry, sameValue } from './entries.js';
import { refreshFilter } from './filter-view.js';
import { indexMatches } from './find-index.js';
import { bounds } from './geometry.js';
import { refreshVisibleCells } from './paint.js';
import { cellChanges } from './requests.js';
import { edits, gesture, model, submission } from './state.js';

const previewDelay = 200;

function needsPendingCalculation() {
    for (const [name, cells] of edits.pending) {
        const worksheet = model.workbook.sheets.find(sheet => sheet.name === name);
        if (!worksheet) continue;
        for (const [cellAddress, entry] of cells) {
            if ((model.workbook.hasPreviewTargets || entry.formula) && !sameValue(entry, originalEntry(worksheet, cellAddress))) return true;
        }
    }
    return false;
}

export function resetPendingCalculation({ discardDisplayResults = false, skipPreview = false } = {}) {
    const previous = edits.calculation;
    if (previous) {
        clearTimeout(previous.timer);
        previous.controller.abort();
    }
    edits.calculation = undefined;
    if (needsPendingCalculation()) {
        const base = model.workbook;
        // Hold at most one preview for grid painting. An empty object allows the saved view.
        let displayResults;
        if (!discardDisplayResults && !submission.conflictRequiresReload) {
            displayResults = previous?.base !== base ? {}
                : previous.sheets ? { sheets: previous.sheets, changes: previous.changes } : previous.displayResults;
        }
        const calculation = { base, controller: new AbortController(), displayResults, state: 'stale' };
        edits.calculation = calculation;
        if (!submission.changes && !submission.conflictRequiresReload && !skipPreview) {
            calculation.state = 'pending';
            calculation.timer = setTimeout(() => calculatePending(calculation), previewDelay);
        }
    }
    return Boolean(previous?.sheets) || previous?.state !== edits.calculation?.state ||
        previous?.displayResults !== edits.calculation?.displayResults;
}

async function calculatePending(calculation) {
    const { base, controller: { signal } } = calculation;
    const inputs = edits.pending;
    try {
        const changes = cellChanges(inputs, base).filter(change => !change.formatOnly);
        const preview = await model.client.preview(base.version, changes, base.csrfToken, signal);
        if (signal.aborted) return;
        if (preview.version === base.version) {
            const sheets = new Map(preview.sheets.map(({ name, cells, charts, invalidFormulas }) =>
                [name, { cells: new Map(cells.map(cell => [cell.address, cell])), charts,
                    invalidFormulas: new Set(invalidFormulas) }]));
            calculation.rejected = undefined;
            for (const [sheet, result] of sheets) {
                for (const cell of result.invalidFormulas) {
                    const entry = inputs.get(sheet)?.get(cell);
                    if (entry?.formula) {
                        calculation.rejected = { sheet, address: cell, value: entry.value };
                        break;
                    }
                }
                if (calculation.rejected) break;
            }
            let hasLimitedCalculations = false;
            for (const worksheet of base.sheets) {
                const sheet = sheets.get(worksheet.name);
                if (sheet) sheet.hasLimitedCalculations = hasOmittedResults(worksheet, sheet.cells);
                hasLimitedCalculations ||= sheet?.hasLimitedCalculations ?? worksheet.hasLimitedCalculations;
            }
            calculation.sheets = sheets;
            calculation.changes = inputs;
            calculation.hasLimitedCalculations = hasLimitedCalculations;
        }
        calculation.state = 'stale';
    } catch {
        if (signal.aborted) return;
        calculation.state = 'failed';
    }
    const hadDisplayResults = Boolean(calculation.displayResults);
    calculation.displayResults = undefined;
    if (calculation.sheets || hadDisplayResults) renderPendingResults();
    else updateCalculationStatus();
    updateNotice();
    updateSaveStatus();
}

function hasOmittedResults(worksheet, results) {
    const changes = edits.pending.get(worksheet.name);
    for (const cellAddress of worksheet.resultAddresses) {
        if (results.has(cellAddress)) continue;
        const change = changes?.get(cellAddress);
        if (!change || change.formula || sameValue(change, originalEntry(worksheet, cellAddress))) return true;
    }
    for (const [cellAddress, entry] of changes ?? []) {
        if (entry.formula && !results.has(cellAddress)) return true;
    }
    return false;
}

export function renderPendingResults() {
    refreshFilter();
    indexMatches(false);
    refreshVisibleCells([], true);
    renderCharts();
    if (!gesture.dragging) updateSummary(bounds());
    updateFindControls();
    updateCalculationStatus();
}
