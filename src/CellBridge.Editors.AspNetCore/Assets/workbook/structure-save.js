import {
    bandingLabel, canAuthorStructure, canEditHeader, canManageNames, canNameSelection, canWriteSheets,
    historyBlocked, selectedHyperlink, selectedNote, sheetCommands, tableActions, validationTarget,
    worksheetDialogOpen, writableSheet
} from './actions.js';
import { address, columnName, gridBounds, rangeAddress, rangeLabel } from './addresses.js';
import { trimStructureHistory } from './cells.js';
import { chartTargetMatches } from './chart-model.js';
import { updateControls, updateValueBar } from './controls.js';
import { setNotice, updateNotice } from './draft.js';
import {
    addSheetButton, grid, sheetMenuButton, sheetNameForm, sheetNameInput, sheetNameMessage, structureOpen,
    valueBar
} from './elements.js';
import { tableAt } from './entries.js';
import { bounds } from './geometry.js';
import { indexWorkbook } from './index-workbook.js';
import { showWorkbook } from './load.js';
import { internalDestination, nameCommands, namedRangeKey, rangeNameError } from './names.js';
import { configureStructure } from './panels.js';
import { reveal } from './render.js';
import { saveCells } from './save.js';
import { session } from './session.js';
import { closeSheetName, openSheetName, tabFor } from './sheets.js';
import { authoring, cursor, edits, model, recordHistory, recovery, redo, submission, transfer, undo } from './state.js';
import {
    showStructureMessage, structureCommandLabels, structureDraftSummary, updateStructureDraft
} from './structure-draft.js';
import { closeStructure, structureSurface } from './structure-surface.js';

function describeStructure(command, direction = '') {
    const { kind, sheet, range, size, name, type, color, operator, value, header } = command;
    const removedLink = kind === 'removeInternalLink' && authoring.target?.link?.internal;
    const label = kind === 'styleTable' && command.bandedRows != null ? bandingLabel(command.bandedRows)
        : kind === 'freezePanes' && range === 'A1' ? 'Unfreeze panes' : structureCommandLabels[kind];
    const details = [
        sheet + ' · ' + (kind === 'removeRule' ? 'Rule ' + command.rule.id : range),
        direction + label,
        command.filter && 'Column ' + columnName(command.filter.column - 1),
        command.filter && JSON.stringify(command.filter.values),
        command.filter?.includeBlanks && 'Include blanks',
        command.link && command.link.sheet + '!' + command.link.address,
        removedLink && removedLink.targetSheet + '!' + address(removedLink.target),
        name,
        size !== undefined && size + (kind === 'rowHeight' ? ' pt' : ' characters'),
        type, color, operator, value?.toString(),
        header != null && (header ? 'Use the first row as headers' : 'No header row')
    ];
    return details.filter(Boolean).join('\n');
}

function rangeCommandMatches(command) {
    const { kind, name, sheet, range } = command;
    if (kind === 'setInternalLink') return !internalDestination(command.link.sheet, command.link.address).error;
    if (kind === 'editRule' || kind === 'removeRule') {
        const current = model.sheet.conditionalFormats?.editable.find(rule => rule.priority === command.rule.id);
        return current && !cursor.filterView && !model.peerRefreshPending && !cursor.selectedChart &&
            authoring.target.selection === rangeLabel(bounds()) &&
            JSON.stringify(current) === JSON.stringify(authoring.target.rule);
    }
    if (nameCommands.has(kind)) {
        if (!(kind === 'editName' ? canManageNames() : canNameSelection()) ||
            rangeLabel(bounds()) !== authoring.target.selection) return false;
        const localSheet = command.type === 'sheet' && sheet;
        if (kind !== 'removeName' && rangeNameError(name, localSheet, command.previousName)) return false;
        if (kind === 'defineName') return range === authoring.target.selection;
        const original = command.previousName ?? name;
        const item = model.workbook.namedRanges.get(namedRangeKey(original, localSheet));
        return item?.sheet === sheet && item.name === original && item.range === (command.previousRange ?? range);
    }
    if (['setDropdown', 'removeDropdown', 'setValidation', 'removeValidation'].includes(kind)) {
        const target = validationTarget(kind === 'setDropdown' || kind === 'removeDropdown');
        return target && authoring.target.selection === rangeLabel(bounds()) &&
            rangeAddress(target.first, target.last) === range &&
            JSON.stringify(target.rule) === JSON.stringify(authoring.target.rule);
    }
    return true;
}

// Both the command and its inverse are version-checked saves. Only move a
// history entry once the server has committed the new workbook revision.
export async function runStructure(command, { fromForm = false, transaction, undoing, chartTarget, tableTarget, nameForm = false,
    attempt, headerDraft } = {}) {
    const managingSheets = sheetCommands.has(command.kind);
    const sourceSheet = transaction?.sheet ?? command.sheet;
    const canRun = managingSheets
        ? () => canWriteSheets() && (transaction || writableSheet(sourceSheet))
        : canAuthorStructure;
    if (authoring.applying || !canRun() || (!fromForm && worksheetDialogOpen())) return;
    const source = undoing ? undo : redo;
    const surface = fromForm ? structureSurface() : undefined;
    const submittedDraft = fromForm ? structureDraftSummary() : undefined;
    const report = fromForm ? showStructureMessage : nameForm ? message => { sheetNameMessage.textContent = message; } : setNotice;
    const editingNote = command.kind === 'setNote' || command.kind === 'removeNote';
    const editingInternalLink = command.kind === 'setInternalLink' || command.kind === 'removeInternalLink';
    const nameSave = nameCommands.has(command.kind);
    if (cursor.filterView && !managingSheets && !editingNote && !editingInternalLink &&
        !(transaction && nameSave) &&
        !['freezePanes', 'showGridlines', 'hideGridlines', 'setHyperlink', 'removeHyperlink'].includes(command.kind)) {
        report('Clear the filter view before changing worksheet structure.');
        return;
    }
    const selection = { active: cursor.active, end: cursor.end, sheet: model.sheet.name, left: grid.scrollLeft, top: grid.scrollTop };
    let nextView;
    if (managingSheets) {
        if (transaction) nextView = transaction.selection;
        else if (command.kind === 'moveSheet') nextView = selection;
        else if (command.kind === 'renameSheet' || command.kind === 'duplicateSheet')
            nextView = { ...selection, sheet: command.name };
        else if (command.kind === 'addSheet') nextView = { sheet: command.name };
        else {
            const index = model.workbook.sheets.indexOf(model.sheet);
            nextView = { sheet: (model.workbook.sheets[index + 1] ?? model.workbook.sheets[index - 1]).name };
        }
    }
    let addNameError;
    let focusTab;
    const focused = document.activeElement;
    authoring.applying = true;
    setNotice();
    valueBar.readOnly = true;
    if (fromForm) {
        surface.cancel.disabled = true;
        showStructureMessage('Saving workbook…', true);
        configureStructure();
    } else {
        authoring.stale = false;
        if (nameForm) report('Saving workbook…');
        else if (!transaction || document.activeElement === document.body) grid.focus({ preventScroll: true });
        updateStructureDraft();
    }

    updateControls();
    try {
        // An explicit Save on a header is already inside the session's flush.
        const flushed = attempt ? await saveCells(false, attempt) !== false : await session.flush({ explicit: true });
        if (authoring.stale && !submission.conflictRequiresReload && !session.recoveryMessage) {
            report('The workbook changed while your cell edits were saving. Please review the selection before trying again.');
            return;
        }
        if (!flushed || edits.pending.size || edits.dimensions.size || !canRun() || model.sheet.name !== sourceSheet) {
            report(session.recoveryMessage || submission.error || 'Save your cell edits before applying this command.');
            if (session.recoveryMessage || submission.error) session.setRecoveryNeeded(true, surface?.container);
            return;
        }
        if (headerDraft && (!canEditHeader(command.range) ||
            model.sheet.cells.get(command.range)?.value !== headerDraft.original.value)) {
            report('The table changed. Copy your header and review the table before renaming it.');
            return;
        }
        if (tableTarget) {
            const { first, table, kind } = tableTarget;
            const current = tableAt(first);
            if (!current || current.name !== table.name ||
                rangeLabel(gridBounds(current.range)) !== rangeLabel(gridBounds(table.range)) ||
                !tableActions(current, tableTarget).includes(kind) ||
                (kind === 'toggleTableBandedRows' && current.showRowStripes !== table.showRowStripes)) {
                authoring.stale = fromForm;
                report('The table changed. Review the table before trying again.');
                return;
            }
            tableTarget.table = current;
        }
        if (fromForm && !rangeCommandMatches(command)) {
            authoring.stale = true;
            report('The range changed. Close this panel and review the selection.');
            return;
        }
        if (fromForm && (authoring.target.link || authoring.target.note)) {
            const original = authoring.target.link ?? authoring.target.note;
            const current = editingNote ? selectedNote() : selectedHyperlink();
            if (!current?.editable || current.range !== original.range ||
                current.url !== original.url || current.text !== original.text ||
                current.allowWeb !== original.allowWeb || current.allowInternal !== original.allowInternal ||
                JSON.stringify(current.internal) !== JSON.stringify(original.internal) ||
                current.value !== original.value || current.formula !== original.formula) {
                authoring.stale = true;
                report('The cell changed. Close this panel and review the ' + (editingNote ? 'note.' : 'link.'));
                return;
            }
        }
        if (chartTarget && !chartTargetMatches(chartTarget)) {
            report('The chart changed. Select the chart again.');
            return;
        }
        if (transaction && (historyBlocked(transaction) || !model.workbook.history || source.at(-1) !== transaction)) {
            report('The workbook changed. This action is no longer available.');
            return;
        }

        authoring.posting = true;
        session.changed();
        updateControls();
        const { version, csrfToken, history } = model.workbook;
        const data = await (attempt ?? session).post(async () => indexWorkbook(transaction
            ? await model.client.restore(version, transaction.restore, csrfToken, history)
            : await model.client.saveEdit(version, command, csrfToken, history ?? undefined)));
        submission.automatic = false;
        submission.error = '';
        if (transaction) {
            source.pop();
            if (!managingSheets) ({ active: cursor.active, end: cursor.end } = transaction.selection);
        }
        if (data.historyReset) trimStructureHistory();
        if (data.history) {
            const action = { sheet: nextView?.sheet ?? command.sheet, command, selection, restore: data.history };
            if (transaction) (undoing ? redo : undo).push(action);
            else recordHistory(action);
        } else {
            undo.length = redo.length = 0;
            setNotice('The workbook was saved, but its undo history is unavailable.');
        }
        transfer.copiedRange = undefined;
        showWorkbook(data, { ownCellSave: editingNote || editingInternalLink, nameSave, view: nextView });
        if (data.history && !submission.notice && (command.kind === 'setValidation' || command.kind === 'removeValidation')) {
            const action = transaction ? undoing ? 'Undid validation change' : 'Redid validation change' :
                command.kind === 'removeValidation' ? 'Removed validation' : 'Saved validation';
            setNotice(action + ' for ' + command.sheet + '!' + command.range + '.');
        }
        if (command.kind === 'freezePanes' && command.range !== 'A1' && command.range === address(cursor.active)) reveal(cursor.active);
        recovery.sheets = recovery.command = undefined;
        session.setRecoveryNeeded(false);
        if (fromForm) {
            if (command.kind === 'deleteSheet') authoring.target.anchor = undefined;
            closeStructure();
        }
        if (nameForm) closeSheetName();
        if (managingSheets && !transaction) focusTab = tabFor(model.sheet?.name);
        return true;
    } catch (error) {
        if (authoring.posting && (session.recoveryMessage || error.status === 409)) {
            const direction = transaction ? (undoing ? 'Undo: ' : 'Redo: ') : '';
            recovery.command = { target: fromForm ? authoring.target : undefined, submittedDraft,
                summary: ['updateChart', 'editRule', 'editName'].includes(command.kind) && submittedDraft
                    ? submittedDraft : describeStructure(command, direction) };
            session.setRecoveryNeeded(true, surface?.container);
        }
        if (transaction && (error.status === 410 || error.status === 422)) source.length = 0;
        if (error.status === 409) {
            submission.conflictRequiresReload = true;
            setNotice('A newer workbook version is available. Reopen the workbook before applying this command.');
        }
        if ((command.kind === 'addSheet' || command.kind === 'duplicateSheet') && !nameForm && !transaction &&
            error.status === 422 && /sheet name.*already in use/i.test(error.message)) {
            addNameError = error.message;
        }
        report(session.recoveryMessage || submission.notice || error.message);
    } finally {
        authoring.applying = authoring.posting = false;
        if (surface) surface.cancel.disabled = false;
        if (structureOpen()) {
            if (!authoring.stale && !submission.conflictRequiresReload && !session.recoveryMessage) {
                // A successful preliminary cell save can replace the worksheet object.
                authoring.target.worksheet = model.sheet;
                authoring.target.pending = edits.pending;
            }
            configureStructure();
        } else updateStructureDraft();
        updateValueBar();
        session.changed();
        updateControls();
        updateNotice();
        // Navigation is disabled until the structural save has settled.
        focusTab?.focus({ preventScroll: true });
        if (transaction && !focused.isConnected && document.activeElement === document.body && !grid.hidden)
            grid.focus({ preventScroll: true });
        if (nameForm && !sheetNameForm.hidden) sheetNameInput.focus({ preventScroll: true });
        if (addNameError) {
            openSheetName(command.sheet, command.kind === 'addSheet' ? addSheetButton : sheetMenuButton,
                { kind: command.kind, value: command.name, message: addNameError });
        }
    }
}
