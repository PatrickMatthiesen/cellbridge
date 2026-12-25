import { columnName } from './addresses.js';
import { draftEntry, editChanged } from './draft.js';
import { entryAt, isBlankEntry, originalEntry } from './entries.js';
import { borderProperties, decimalPresets, storedNumberPattern } from './format.js';
import { savedSizes } from './geometry.js';
import { edits, inputState, model, recovery } from './state.js';
import { failedStructureCommandIsOpen, structureDraftSummary, structureFieldsChanged } from './structure-draft.js';

function recoveryCell(entry) {
    const { bold, italic, color, fill, numberFormat, currency, decimals, underline, strike, wrap, horizontal, vertical,
        fontName, fontSize } = entry.format;
    const contents = entry.formula ? 'Formula: ' + (entry.value.startsWith('=') ? '' : '=') + entry.value
        : isBlankEntry(entry) ? 'Blank cell' : entry.value === '' ? 'Empty text'
        : entry.numeric ? 'Number: ' + entry.value
        : storedNumberPattern.test(entry.value) ? 'Text: ' + entry.value + "\nTo enter as text, type: '" + entry.value
        : 'Value: ' + entry.value;
    return contents + '\nFormat: ' + [
        bold ? 'bold' : 'regular weight', italic ? 'italic' : 'upright',
        'text color ' + color, 'fill ' + fill, 'number format ' + (entry.format.numberCode ?? numberFormat),
        'indent ' + entry.format.indent,
        ...borderProperties.map(property => {
            const stroke = entry.format[property];
            return property.slice(6).toLowerCase() + ' border ' + stroke.style + (stroke.color ? ' ' + stroke.color : '');
        }),
        ...(numberFormat === 'currency' ? [currency ?? 'USD'] : []),
        ...(decimalPresets.has(numberFormat) ? [(decimals ?? 2) + ' decimal places'] : []),
        underline ? 'underline' : 'no underline', strike ? 'strikethrough' : 'no strikethrough',
        wrap ? 'wrap text' : 'no wrap', horizontal + ' horizontal alignment', vertical + ' vertical alignment',
        fontName || 'default font', fontSize ? fontSize + ' pt' : 'default font size',
    ].join(', ');
}

export function recoveryReport() {
    const local = [];
    const comparison = [];
    const sameCommand = failedStructureCommandIsOpen();
    const formSummary = (sameCommand || structureFieldsChanged()) && structureDraftSummary();
    const draft = formSummary && (!sameCommand || formSummary !== recovery.command.submittedDraft) ? formSummary : '';
    const replacesCommand = draft && sameCommand;
    const latest = Boolean(recovery.sheets && !recovery.command);
    for (const sheet of model.workbook?.sheets ?? []) {
        const cells = new Map(edits.pending.get(sheet.name));
        for (const address of recovery.uncertainCells?.get(sheet.name)?.keys() ?? []) {
            if (!cells.has(address)) cells.set(address, originalEntry(sheet, address));
        }
        if (sheet.name === inputState.edit?.sheet && editChanged()) {
            cells.set(inputState.edit.address, { ...draftEntry(), format: entryAt(sheet, inputState.edit.address).format });
        }
        const savedSheet = latest ? recovery.sheets.find(other => other.name === sheet.name) : sheet;
        for (const { sheet: name, axis, index, size } of edits.dimensions.values()) {
            if (name !== sheet.name) continue;
            const heading = name + ' · ' + (axis === 'row' ? 'Row ' + index + ' height' :
                'Column ' + columnName(index - 1) + ' width') + ': ';
            local.push(heading + (size ?? 'Default'));
            comparison.push(heading + (savedSizes(savedSheet, axis)?.[index] ?? 'Default'));
        }
        for (const [address, entry] of cells) {
            const heading = sheet.name + ' · ' + address + '\n';
            local.push(heading + recoveryCell(entry));
            const saved = originalEntry(savedSheet, address);
            const result = saved.formula ? savedSheet.cells.get(address)?.value : null;
            comparison.push(heading + recoveryCell(saved) + (result ? '\nSaved formula result: ' + result : ''));
        }
    }
    if (recovery.command && !replacesCommand) local.push(recovery.command.summary);
    if (draft) local.push(draft);
    return { local: local.join('\n\n'), comparison: comparison.join('\n\n'), latest,
        description: 'Copy or download these edits as text before reopening the workbook.' };
}
