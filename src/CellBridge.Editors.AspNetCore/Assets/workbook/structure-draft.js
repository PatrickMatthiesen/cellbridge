import { canAuthorStructure } from './actions.js';
import { rangeAddress } from './addresses.js';
import { updateSaveStatus } from './draft.js';
import { element, structureOpen } from './elements.js';
import { validationOperators } from './entries.js';
import { session } from './session.js';
import { authoring, recovery } from './state.js';
import { structureSurface } from './structure-surface.js';

export const structureDefaults = new Map();

export const structureCommandLabels = {
    defineName: 'Define name',
    editName: 'Edit name',
    removeName: 'Remove name',
    setDropdown: 'Create dropdown',
    removeDropdown: 'Remove dropdown',
    setValidation: 'Data validation',
    removeValidation: 'Remove validation',
    setNote: 'Set note',
    removeNote: 'Remove note',
    setHyperlink: 'Set link',
    removeHyperlink: 'Remove link',
    setInternalLink: 'Set worksheet link',
    removeInternalLink: 'Remove worksheet link',
    freezePanes: 'Freeze panes',
    setAutoFilter: 'Set worksheet filter range',
    setAutoFilterCriteria: 'Save filter',
    clearAutoFilterCriteria: 'Clear saved filters',
    removeAutoFilter: 'Remove filter arrows',
    hideGridlines: 'Hide gridlines',
    showGridlines: 'Show gridlines',
    addSheet: 'Add worksheet',
    moveSheet: 'Move worksheet',
    duplicateSheet: 'Duplicate worksheet',
    renameSheet: 'Rename worksheet',
    deleteSheet: 'Delete worksheet',
    insertRow: 'Insert row',
    deleteRow: 'Delete row',
    insertColumn: 'Insert column',
    deleteColumn: 'Delete column',
    rowHeight: 'Set row height',
    columnWidth: 'Set column width',
    merge: 'Merge cells',
    split: 'Unmerge cells',
    border: 'Apply borders',
    createTable: 'Create table',
    renameTable: 'Rename table',
    resizeTable: 'Resize table',
    styleTable: 'Change table style',
    renameTableHeader: 'Rename table header',
    toggleTableTotals: 'Toggle table totals row',
    setTableColumnFormula: 'Set calculated column formula',
    clearTableColumnFormula: 'Replace calculated column with values',
    deleteTable: 'Convert table to range',
    addChart: 'Insert chart',
    updateChart: 'Edit chart',
    deleteChart: 'Delete chart',
    positionChart: 'Position chart',
    addRule: 'Add conditional formatting',
    editRule: 'Manage conditional formatting rules',
    removeRule: 'Remove conditional formatting rule',
    clearRules: 'Clear conditional formatting'
};

export function showStructureMessage(message, saving = false) {
    const structureMessage = structureSurface().message;
    structureMessage.textContent = message;
    structureMessage.hidden = !message;
    structureMessage.dataset.state = saving ? 'saving' : 'error';
}

function visibleStructureInputs() {
    return structureSurface().inputs.filter(input => !input.closest('[hidden]'));
}

export function structureFieldsChanged() {
    return structureOpen() && visibleStructureInputs().some(input =>
        input.value !== structureDefaults.get(input) || input.validity.badInput);
}

export function failedStructureCommandIsOpen() {
    return structureOpen() && recovery.command && recovery.command.target === authoring.target;
}

export function keepStructureOpen() {
    return authoring.applying || structureFieldsChanged() || failedStructureCommandIsOpen();
}

export function updateStructureDraft(event) {
    if (event && !structureSurface().message.hidden && !authoring.applying && !authoring.stale && canAuthorStructure()) {
        showStructureMessage('');
    }
    const hadDraft = session.draftDirty;
    session.setDraftDirty(authoring.applying || structureFieldsChanged() ||
        failedStructureCommandIsOpen() && structureDraftSummary() === recovery.command.submittedDraft);
    if (hadDraft !== session.draftDirty) updateSaveStatus();
}

export function structureDraftSummary() {
    const { kind, sheet, first, last, chartTarget } = authoring.target;
    return [
        sheet + ' · ' + rangeAddress(first, last),
        structureCommandLabels[kind],
        ...(kind === 'editName' ? ['Original name: ' + authoring.target.originalName.name] : []),
        ...(kind === 'editRule' ? [ruleLabel(authoring.target.rule)] : []),
        ...(chartTarget ? ['Chart: ' + chartTarget.title] : []),
        ...visibleStructureInputs().map(input => input.name + ': ' + input.value),
    ].join('\n');
}

export function showFieldError(field, error, message = element(field.id + 'Error')) {
    if (error) field.setAttribute('aria-invalid', 'true');
    else field.removeAttribute('aria-invalid');
    if (message.textContent !== (error ?? '')) message.textContent = error ?? '';
    message.hidden = !error;
}

export function ruleLabel(rule) {
    const test = rule.comparison;
    const condition = test ? validationOperators[test.operator] + ' ' + test.first +
        (test.second == null ? '' : ' and ' + test.second) :
        rule.dataBar ? 'Data bar' : rule.colorScale ? 'Color scale' : 'Text equals "' + rule.text + '"';
    return rule.priority + ' · ' + rule.range + ' · ' + condition;
}

export function prefillStructureInput(input, value) {
    input.value = value;
    structureDefaults.set(input, input.value);
}
