import { panelReview, validationCellLimit } from './actions.js';
import { address, gridRange, parseAddress, rangeAddress } from './addresses.js';
import {
    chartCategories, chartLegend, chartSeries, dropdownOptions, element, hyperlinkAddress, hyperlinkKind,
    hyperlinkSheet, hyperlinkUrl, nameList, noteText, openHyperlink, openInternalLink, rangeAddressInput,
    rangeName, rangeScope, removeDropdown, removeHyperlink, removeNote, removeValidation, structureApply,
    structureCancel, validationOperator
} from './elements.js';
import { twoValidationBounds } from './entries.js';
import { noteError, safeWebAddress, validValidationBound } from './index-workbook.js';
import { internalDestination, rangeNameError, resolveNamedRange } from './names.js';
import { session } from './session.js';
import { authoring, model, submission } from './state.js';
import { inspectorSurface } from './structure-surface.js';
import {
    prefillStructureInput, showFieldError, structureDefaults, structureFieldsChanged
} from './structure-draft.js';

const chartTitle = element('chart-title');

const validationType = element('validation-type');

const validationFirst = element('validation-formula1');
const validationSecond = element('validation-formula2');
const validationSource = element('validation-source');
const validationChoices = element('validation-choices');
const validationAllowBlank = element('validation-allow-blank');

export function namedRangeFields() {
    const { sheet, originalName, selection } = authoring.target;
    const name = rangeName.value;
    const local = originalName?.local ?? (rangeScope.value === 'sheet');
    const nameError = rangeNameError(name, local && sheet, originalName?.name);
    const command = { sheet, name, ...(local && { type: 'sheet' }) };
    if (!originalName) return { nameError, command: { ...command, kind: 'defineName', range: selection } };
    const cells = rangeAddressInput.value.split(':').map(parseAddress);
    const [start, end = start] = cells;
    if (cells.length > 2 || !start || !end || start.row > end.row || start.column > end.column)
        return { nameError, addressError: 'Enter one cell or rectangle in ' + gridRange + ', such as A2:B10.' };
    const range = rangeAddress(start, end);
    if (range === originalName.range && name === originalName.name) return { nameError };
    return { nameError, command: { ...command, kind: 'editName', range,
        previousName: originalName.name, previousRange: originalName.range } };
}

export function configureNames(locked) {
    const { editable, originalName } = authoring.target;
    const { nameError, addressError, command } = namedRangeFields();
    showFieldError(rangeName, rangeName.value || originalName ? nameError : '', element('range-name-error'));
    showFieldError(rangeAddressInput, addressError, element('range-address-error'));
    element('range-name-field').hidden = !editable;
    rangeName.disabled = locked || !editable;
    rangeScope.disabled = locked || !editable || Boolean(originalName);
    rangeAddressInput.parentElement.hidden = !originalName;
    rangeAddressInput.disabled = locked || !originalName;
    const unavailable = authoring.applying || authoring.stale || Boolean(panelReview(authoring.target)) || structureFieldsChanged();
    for (const button of nameList.querySelectorAll('button'))
        button.disabled = unavailable || (locked && button.matches('[data-remove-name], [data-edit-name]'));
    structureApply.hidden = !editable;
    structureApply.disabled ||= !editable || !command || Boolean(nameError || addressError);
    if (originalName) structureApply.textContent = 'Save name';
    if (!editable) structureCancel.textContent = 'Close';
}

export function dropdownError(text) {
    if (text.length > 255 || text.replaceAll('"', '""').length > 255)
        return 'Use up to 255 characters including line breaks. Double quotes count twice.';
    if (text.split('\n').some(option => !option.trim() || /[,\p{Cc}\ud800-\udfff\ufffe\uffff]/u.test(option)))
        return 'Enter one option per line without blank lines, commas or control characters.';
}

export function configureDropdown() {
    const { first, last, rule } = authoring.target;
    const changed = dropdownOptions.value !== structureDefaults.get(dropdownOptions);
    const tooLarge = (last.row - first.row + 1) * (last.column - first.column + 1) > validationCellLimit;
    const error = tooLarge ? 'Choose up to 10,000 cells.' : changed ? dropdownError(dropdownOptions.value) : '';
    showFieldError(dropdownOptions, error, element('dropdown-error'));
    removeDropdown.hidden = !rule;
    removeDropdown.disabled = !rule || structureApply.disabled || changed;
    structureApply.textContent = rule ? 'Save dropdown' : 'Create dropdown';
    structureApply.disabled ||= !changed || Boolean(error);
}

export function prepareValidation(rule) {
    const source = rule?.sourceName ?? '';
    const names = new Set();
    for (const item of model.workbook.namedRanges.values()) {
        const { name, cells } = item;
        if (resolveNamedRange(name) !== item) continue;
        const [start, end = start] = cells;
        if ((start.row === end.row || start.column === end.column) &&
            Math.max(end.row - start.row, end.column - start.column) < 256) names.add(name);
    }
    if (source) names.add(source);
    validationSource.replaceChildren(new Option('Enter options', ''),
        ...[...names].map(name => new Option('Named range: ' + name, name)));
    prefillStructureInput(validationType, rule?.type ?? 'decimal');
    prefillStructureInput(validationOperator, rule?.operator ?? 'between');
    prefillStructureInput(validationFirst, rule?.choices ? '' : rule?.formula1 ?? rule?.minimum ?? '');
    prefillStructureInput(validationSecond, rule?.choices ? '' : rule?.formula2 ?? rule?.maximum ?? '');
    prefillStructureInput(validationSource, source);
    prefillStructureInput(validationChoices, rule?.literalList ? rule.choices.join('\n') : '');
    validationAllowBlank.checked = rule?.allowBlank ?? true;
    prefillStructureInput(validationAllowBlank, String(validationAllowBlank.checked));
}

export function validationFields() {
    const type = validationType.value;
    const allowBlank = validationAllowBlank.checked;
    if (type === 'list') {
        const sourceName = validationSource.value;
        if (sourceName) return { validation: { type, allowBlank, sourceName } };
        const text = validationChoices.value;
        const error = dropdownError(text);
        return error ? { field: validationChoices, error } : { validation: { type, allowBlank, choices: text.split('\n') } };
    }
    const operator = validationOperator.value;
    const both = twoValidationBounds(operator);
    for (const field of both ? [validationFirst, validationSecond] : [validationFirst]) {
        if (!validValidationBound(field.value.trim(), type === 'decimal')) {
            return { field, error: type === 'whole' ? 'Enter a whole number with up to 15 digits.' :
                'Enter a number with up to 15 significant digits. Use a period for decimals.' };
        }
    }
    const formula1 = validationFirst.value.trim();
    const formula2 = validationSecond.value.trim();
    if (both && Number(formula1) > Number(formula2))
        return { field: validationSecond, error: 'The maximum must be at least the minimum.' };
    return { validation: { type, operator, formula1, ...(both && { formula2 }), allowBlank } };
}

export function configureValidation() {
    const list = validationType.value === 'list';
    const both = twoValidationBounds(validationOperator.value);
    validationOperator.parentElement.hidden = list;
    element('validation-bounds').hidden = list;
    element('validation-first-label').textContent = both ? 'Minimum' : 'Value';
    validationSecond.parentElement.hidden = !both;
    validationSource.parentElement.hidden = !list;
    validationChoices.parentElement.hidden = !list || Boolean(validationSource.value);
    validationAllowBlank.value = String(validationAllowBlank.checked);
    const { rule } = authoring.target;
    const changed = structureFieldsChanged();
    const { field, error } = validationFields();
    for (const input of [validationFirst, validationSecond, validationChoices]) input.removeAttribute('aria-invalid');
    showFieldError(field ?? validationFirst, changed ? error : '', element('validation-error'));
    const help = list ? validationSource.value
        ? 'Use a named row or column of text values.' : 'Use up to 255 characters across all options, without commas.'
        : validationType.value === 'whole' ? 'Enter whole numbers without thousands separators.' :
            'Use a period for decimals and omit thousands separators.';
    inspectorSurface.help.textContent = help + (rule?.prompt || rule?.error ? ' Existing prompts and error messages stay unchanged.' : '');
    inspectorSurface.help.hidden = false;
    removeValidation.hidden = !rule;
    removeValidation.disabled = !rule || inspectorSurface.apply.disabled || changed;
    inspectorSurface.apply.textContent = rule ? 'Save validation' : 'Add validation';
    inspectorSurface.apply.disabled ||= !changed || Boolean(error);
}

export function configureHyperlink(link, locked) {
    const internal = hyperlinkKind.value === 'internal';
    const saved = link.internal ?? link.url;
    const readOnly = locked || !link.editable;
    hyperlinkKind.disabled = readOnly || !link.allowWeb || !link.allowInternal;
    hyperlinkUrl.parentElement.hidden = hyperlinkUrl.disabled = internal;
    hyperlinkUrl.readOnly = readOnly;
    element('hyperlink-destination').hidden = !internal;
    hyperlinkSheet.disabled = !internal || readOnly;
    hyperlinkAddress.disabled = !internal;
    hyperlinkAddress.readOnly = readOnly;
    const message = element('hyperlink-error');
    let changed, valid;
    if (internal) {
        const { link: destination, error } = internalDestination(hyperlinkSheet.value, hyperlinkAddress.value);
        showFieldError(hyperlinkAddress, hyperlinkAddress.value && error, message);
        valid = link.allowInternal && !error;
        changed = !link.internal || destination?.sheet !== link.internal.targetSheet ||
            destination?.address !== address(link.internal.target);
    } else {
        valid = link.allowWeb && safeWebAddress(hyperlinkUrl.value);
        changed = hyperlinkUrl.value !== link.url;
        showFieldError(hyperlinkUrl, valid || !hyperlinkUrl.value ? '' :
            'Enter a full HTTP or HTTPS address without spaces or sign-in details.', message);
    }
    const stale = panelReview(authoring.target) || authoring.stale || submission.conflictRequiresReload || session.recoveryMessage;
    const showSaved = Boolean(saved && !stale && !authoring.applying && !structureFieldsChanged());
    element('hyperlink-actions').hidden = !showSaved;
    openHyperlink.hidden = internal;
    openInternalLink.hidden = !internal;
    openInternalLink.disabled = !internal || !showSaved;
    if (showSaved && link.url) openHyperlink.href = link.url;
    else openHyperlink.removeAttribute('href');
    removeHyperlink.hidden = !link.editable;
    removeHyperlink.disabled = !showSaved || readOnly;
    structureApply.hidden = !link.editable;
    structureApply.textContent = saved ? 'Save link' : 'Add link';
    structureApply.disabled ||= !link.editable || !valid || !changed;
}

export function configureNote(note, locked) {
    const changed = noteText.value !== structureDefaults.get(noteText);
    const error = noteError(noteText.value);
    const message = element('note-error');
    message.hidden = !changed || !error;
    message.textContent = message.hidden ? '' : error;
    if (message.hidden) noteText.removeAttribute('aria-invalid');
    else noteText.setAttribute('aria-invalid', 'true');
    noteText.readOnly = locked || !note.editable;
    removeNote.hidden = !note.editable || !note.text;
    removeNote.disabled = removeNote.hidden || structureApply.disabled || changed;
    structureApply.hidden = !note.editable;
    structureApply.textContent = 'Save';
    structureApply.disabled ||= !note.editable || Boolean(error) || !changed;
}

export function prepareChartFields(chart) {
    prefillStructureInput(chartTitle, chart.title ?? '');
    chartLegend.checked = Boolean(chart.legend);
    prefillStructureInput(chartLegend, String(chartLegend.checked));
    chartCategories.row.hidden = !chart.categorySource;
    chartCategories.heading.textContent = 'Categories';
    if (chart.categorySource) prepareSource(chartCategories, chart.categorySource);
    chartSeries.forEach((fields, index) => {
        const series = chart.series[index];
        fields.row.hidden = !series;
        if (!series) return;
        fields.heading.textContent = series.name || 'Series ' + (index + 1);
        prefillStructureInput(fields.color, window.CellBridgeWorkbookCharts.seriesColor(series, index));
        fields.row.querySelector('.chart-source').hidden = !series.source;
        if (series.source) prepareSource(fields, series.source);
    });

    function prepareSource(fields, source) {
        fields.sheet.replaceChildren(...model.workbook.sheets.map(({ name }) => new Option(name, name)));
        prefillStructureInput(fields.sheet, source.sheet);
        prefillStructureInput(fields.range, source.range);
    }
}

export function chartChanges(chart) {
    const changes = { id: chart.id };
    const changed = input => input.value !== structureDefaults.get(input);
    if (changed(chartTitle) && chartTitle.value.trim() !== (chart.title ?? '')) changes.title = chartTitle.value.trim();
    if (changed(chartLegend)) changes.legend = chartLegend.checked;
    const categories = changedSource(chartCategories, chart.categorySource);
    if (categories) changes.categorySource = categories;
    const series = [];
    chart.series.forEach((item, index) => {
        const fields = chartSeries[index];
        const source = changedSource(fields, item.source);
        const color = changed(fields.color) ? fields.color.value.toUpperCase() : undefined;
        if (source || color) series.push({ index, color, source });
    });
    if (series.length) changes.series = series;
    if (Object.keys(changes).length === 1) throw new Error('Change a chart setting before applying.');
    return changes;

    function changedSource(fields, original) {
        if (!original || !changed(fields.sheet) && !changed(fields.range)) return;
        const positions = fields.range.value.split(':').map(parseAddress);
        const [start, end = start] = positions;
        if (!fields.sheet.value || positions.length > 2 || !start || !end ||
            start.row > end.row || start.column > end.column || start.row !== end.row && start.column !== end.column ||
            end.row - start.row >= 128 || end.column - start.column >= 128) {
            fields.range.focus();
            throw new Error('Choose up to 128 cells in one row or column for ' + fields.heading.textContent + '.');
        }
        const range = rangeAddress(start, end);
        if (range !== original.range || fields.sheet.value !== original.sheet)
            return { sheet: fields.sheet.value, range };
    }
}
