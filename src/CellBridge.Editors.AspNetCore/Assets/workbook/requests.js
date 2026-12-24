import {
    applyEntryDifference, formatDifference, hasCanonicalNumberSpelling, inputIsNumber, isEditedNumber,
    originalEntry, sameEntry, sameNumberPreset, sameValue
} from './entries.js';
import { formatReferences } from './format.js';
import { savedSizes } from './geometry.js';
import { changeLimit, requestLimit } from './limits.js';
import { edits, model, redo, submission, undo } from './state.js';

const requestEncoder = new TextEncoder();
const requestEnvelopeSizes = new WeakMap();
const cellChangeSizes = new WeakMap();
const preSaveEntries = new WeakMap();

function cellChange(worksheet, cellAddress, entry, original) {
    const formatOnly = sameValue(entry, original);
    const format = formatDifference(original.format, entry.format);
    // A pending preset can be copied to another cell before it has a native format ID.
    // Preserve the source grouping even if the destination currently uses the opposite.
    if (format && ['number', 'percent'].includes(format.numberFormat) && format.numberFormatId == null &&
        (format.grouped || original.format.grouped)) format.grouped = Boolean(format.grouped);
    else if (format) delete format.grouped;
    const change = { sheet: worksheet.name, address: cellAddress, value: formatOnly ? '' : entry.value };
    if (format && Object.keys(format).length) change.format = format;
    if (formatOnly) {
        if (!change.format) return;
        change.formatOnly = true;
    } else if (entry.formula) change.formula = true;
    else if (entry.literalType === 'number' && (!isEditedNumber(entry.value) || !hasCanonicalNumberSpelling(entry.value) ||
        original.numeric && Number(original.value) === Number(entry.value)))
        change.literalType = 'number';
    else if (!entry.numeric && (entry.literalType === 'string' || inputIsNumber(worksheet, cellAddress, entry.value)))
        change.literalType = 'string';
    return change;
}

export function cellChanges(changedSheets, base) {
    const changes = [];
    for (const [sheetName, cells] of changedSheets) {
        const worksheet = base.sheets.find(sheet => sheet.name === sheetName);
        for (const [cellAddress, entry] of cells) {
            const change = cellChange(worksheet, cellAddress, entry, originalEntry(worksheet, cellAddress));
            if (change) changes.push(change);
        }
    }
    return changes;
}

function preSaveEntry(worksheet, cellAddress, submitted) {
    let entries = preSaveEntries.get(worksheet);
    if (!entries) preSaveEntries.set(worksheet, entries = new WeakMap());
    let entry = entries.get(submitted);
    if (!entry) {
        entry = originalEntry(worksheet, cellAddress);
        entries.set(submitted, entry);
    }
    return entry;
}

export function changesAfterSave(latest, savedWorkbook) {
    const remaining = new Map(latest);
    for (const [sheetName, submittedCells] of submission.changes) {
        const originalSheet = model.workbook.sheets.find(worksheet => worksheet.name === sheetName);
        const savedSheet = savedWorkbook?.sheets.find(worksheet => worksheet.name === sheetName);
        const cells = new Map(remaining.get(sheetName));
        for (const [cellAddress, submitted] of submittedCells) {
            // A missing entry can be an undo to the state before this save.
            const desired = cells.get(cellAddress) ?? preSaveEntry(originalSheet, cellAddress, submitted);
            const saved = savedSheet ? originalEntry(savedSheet, cellAddress) : submitted;
            const rebased = savedSheet ? applyEntryDifference(submitted, desired, saved) : desired;
            if (sameEntry(rebased, saved)) cells.delete(cellAddress);
            else cells.set(cellAddress, rebased);
        }
        if (cells.size) remaining.set(sheetName, cells);
        else remaining.delete(sheetName);
    }
    return remaining;
}

export function acknowledgeFormats(savedWorkbook) {
    const acknowledged = new Map();
    for (const { sheet, address, format } of cellChanges(submission.changes, model.workbook)) {
        const preset = format?.numberFormat && format.numberFormat !== 'general' && format.numberFormatId === undefined;
        if (!preset && format?.fontName !== '' && format?.fontSize !== 0) continue;
        const worksheet = savedWorkbook.sheets.find(worksheet => worksheet.name === sheet);
        if (!worksheet) continue;
        const saved = originalEntry(worksheet, address).format;
        if (!acknowledged.has(sheet)) acknowledged.set(sheet, new Map());
        acknowledged.get(sheet).set(address, { saved, submitted: format, preset });
    }
    if (!acknowledged.size) return;

    // A structural command separates different cell coordinates and format IDs.
    for (const history of [undo, redo]) for (let i = history.length - 1; i >= 0; i--) {
        const transaction = history[i];
        if (transaction.restore) break;
        const cells = acknowledged.get(transaction.sheet);
        if (!cells) continue;
        for (const change of transaction.changes) {
            const resolved = cells.get(change.address);
            if (!resolved) continue;
            // The server returns the assigned number format ID and inherited font
            // values. Returning to this point in history must leave the sheet clean.
            const { saved, submitted, preset } = resolved;
            for (const key of ['previous', 'entry']) {
                const snapshot = change[key];
                const { format } = snapshot;
                const next = { ...format };
                // A single-section custom code can be returned as the matching built-in preset.
                if (preset && (sameNumberPreset(saved, submitted) || submitted.numberFormat === 'custom' &&
                    ['number', 'percent'].includes(saved.numberFormat)) &&
                    sameNumberPreset(format, submitted) && format.numberFormatId === undefined) {
                    next.numberFormat = saved.numberFormat;
                    for (const reference of formatReferences.numberFormat) next[reference] = saved[reference];
                }
                if (submitted.fontName === '' && format.fontName === '') next.fontName = saved.fontName;
                if (submitted.fontSize === 0 && format.fontSize === 0) next.fontSize = saved.fontSize;
                change[key] = { ...snapshot, format: next };
            }
        }
    }
}

function cellChangeSize(worksheet, cellAddress, entry, submitted) {
    // An entry belongs to one cell. Its patch can differ between workbook revisions and the submitted batch.
    const baseline = submitted ?? worksheet;
    let sizes = cellChangeSizes.get(baseline);
    if (!sizes) cellChangeSizes.set(baseline, sizes = new WeakMap());
    let size = sizes.get(entry);
    if (size === undefined) {
        const change = cellChange(worksheet, cellAddress, entry, submitted ?? originalEntry(worksheet, cellAddress));
        size = change ? requestEncoder.encode(JSON.stringify(change)).length : 0;
        sizes.set(entry, size);
    }
    return size;
}

export function fitsSaveRequest(changes, base = model.workbook, baseChanges, sizes = edits.dimensions) {
    let changeCount = 0;
    for (const cells of changes.values()) changeCount += cells.size;
    if (changeCount > changeLimit || sizes.size > changeLimit) return false;
    let bytes = requestEnvelopeSizes.get(base);
    if (bytes === undefined) {
        bytes = requestEncoder.encode(JSON.stringify({ version: base.version, changes: [], history: base.history ?? undefined })).length;
        requestEnvelopeSizes.set(base, bytes);
    }
    if (sizes.size) bytes += requestEncoder.encode(JSON.stringify({ dimensions: [...sizes.values()] })).length - 1;
    let separator = 0;
    for (const [name, cells] of changes) {
        const worksheet = base.sheets.find(sheet => sheet.name === name);
        const submittedCells = baseChanges?.get(name);
        for (const [cellAddress, entry] of cells) {
            const size = cellChangeSize(worksheet, cellAddress, entry, submittedCells?.get(cellAddress));
            if (!size) continue;
            bytes += size + separator;
            if (bytes > requestLimit) return false;
            separator = 1; // One comma between serialized changes, even across sheets.
        }
    }
    return bytes <= requestLimit;
}

// Like a cell, a size can be changed again or undone while the previous
// value is in flight. If undone, put the pre-save native size back next.
export function dimensionsAfterSave(latest) {
    if (!submission.dimensions.size) return latest;
    const remaining = new Map(latest);
    for (const [key, submitted] of submission.dimensions) {
        if (latest.get(key)?.size === submitted.size) remaining.delete(key);
        else if (!latest.has(key)) {
            const worksheet = model.workbook.sheets.find(sheet => sheet.name === submitted.sheet);
            const size = savedSizes(worksheet, submitted.axis)?.[submitted.index] ?? null;
            remaining.set(key, { ...submitted, size });
        }
    }
    return remaining;
}
