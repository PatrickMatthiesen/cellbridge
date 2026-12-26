import { bindFontPicker } from '../editor-fonts.js';
import { canEditSelection, worksheetDialogOpen } from './actions.js';
import { rangeLabel } from './addresses.js';
import { record } from './cells.js';
import { changeNumberPreset, dateEntry } from './display.js';
import { setNotice } from './draft.js';
import {
    alignmentButtons, alignments, applyBorder, borderColor, borderEdge, borderStyle, colorTools, currencyButton, decreaseDecimal,
    element, fontInputs, fontMenus, formatError, formatPanel, formatToggles, formatToolsButton, grid,
    groupDigits, increaseDecimal, indentInput, noFillButton, numberCodeInput, numberFormat, percentStyle, resetFontButtons
} from './elements.js';
import { entryAt, readOnlyCell, sameFormatValue, selectedAddresses, validationAt } from './entries.js';
import {
    alignmentValues, borderProperties, borderStrokes, currencyNames, customFormatHelp, decimalPresets,
    defaultFormat, formatReferences, hexColor, noBorder, unsupportedNumberFormat, validFontName, validFontSize,
    validNumberCode
} from './format.js';
import { updateBorderActions, updateFormatControls } from './format-controls.js';
import { finishSelectionEdit } from './formulas.js';
import { bounds } from './geometry.js';
import { authoring, model } from './state.js';

function applyFormat(property, value) {
    if (!canEditSelection() || worksheetDialogOpen() || authoring.applying || !finishSelectionEdit()) return false;
    setNotice();
    const applied = record(formatChanges(property, value));
    if (applied) formatToolsButton.setAttribute('aria-expanded', 'false');
    if (document.activeElement !== fontInputs[property])
        grid.focus({ preventScroll: true });
    return applied;
}

function* formatChanges(property, value) {
    for (const cellAddress of selectedAddresses(bounds())) {
        const entry = entryAt(model.sheet, cellAddress);
        if (readOnlyCell(model.sheet, cellAddress) || validationAt(model.sheet, cellAddress)) {
            setNotice('The selection includes read-only cell ' + cellAddress + '.');
            yield null;
            return;
        }
        if (property === 'numberFormat') {
            if (unsupportedNumberFormat(entry.format)) {
                setNotice(customFormatHelp);
                yield null;
                return;
            }
            const format = changeNumberPreset(entry.format, cellAddress, value);
            const date = value === 'date' && !entry.formula && !entry.numeric &&
                dateEntry(entry.value, format, model.sheet, cellAddress);
            if (date || format !== entry.format) yield { address: cellAddress, entry: date || { ...entry, format } };
            continue;
        }
        if (sameFormatValue(entry.format[property], value)) continue;
        if (entry.format[property]?.style === 'unsupported') {
            setNotice('Use Excel to change the unsupported border in ' + cellAddress + '.');
            yield null;
            return;
        }
        if (property === 'fontName' && !validFontName(entry.format.fontName)) {
            setNotice('The original font in ' + cellAddress + ' cannot be restored here. Change it in Excel.');
            yield null;
            return;
        }
        const format = { ...entry.format, [property]: value };
        for (const reference of formatReferences[property] ?? []) delete format[reference];
        yield { address: cellAddress, entry: { ...entry, format } };
    }
}

export function toggleFormat(property, button) {
    if (!button.disabled) applyFormat(property, button.getAttribute('aria-pressed') !== 'true');
}

function prepareFormatChoice(button, choose) {
    if (button.disabled || !finishSelectionEdit()) return;
    const sheet = model.sheet.name;
    const selection = rangeLabel(bounds());
    return value => {
        if (!button.disabled && sheet === model.sheet?.name && selection === rangeLabel(bounds())) choose(value);
    };
}

function bindFormatMenu(button, id, choices, current, choose) {
    function open() {
        const commit = prepareFormatChoice(button, choose);
        if (!commit) return;
        const menu = window.CellBridgeMenu;
        if (button.getAttribute('aria-expanded') === 'true') return menu.close(true);
        const selected = current();
        menu.open({
            id, anchor: button, label: button.getAttribute('aria-label'),
            items: choices.map(([value, label]) => ({
                label, icon: value === selected ? '✓' : ' ',
                run: () => commit(value),
            })),
            onClose: () => button.setAttribute('aria-expanded', 'false')
        });
        if (menu.isOpen) button.setAttribute('aria-expanded', 'true');
    }
    button.addEventListener('click', open);
    button.addEventListener('keydown', event => {
        if (event.key !== 'ArrowDown' || event.isComposing || event.ctrlKey || event.metaKey) return;
        event.preventDefault();
        open();
    });
}

function bindFormatInput(input, button, property, parse, message) {
    function commit() {
        if (input.disabled) return;
        const value = parse(input.value);
        if (value === undefined) {
            formatError.textContent = message;
            formatError.hidden = false;
            input.focus();
            return;
        }
        formatError.hidden = true;
        applyFormat(property, value);
    }
    button.addEventListener('click', commit);
    input.addEventListener('input', () => { formatError.hidden = true; });
    input.addEventListener('keydown', event => {
        if (event.key !== 'Enter' || event.isComposing) return;
        event.preventDefault();
        commit();
    });
}

export function bindFormatting() {
    for (const [property, button] of Object.entries(formatToggles)) {
        button.addEventListener('click', () => toggleFormat(property, button));
    }
    for (const [property, select] of Object.entries(alignments)) {
        select.addEventListener('change', () => {
            if (!select.disabled && alignmentValues[property].includes(select.value)) applyFormat(property, select.value);
            updateFormatControls();
        });
    }

    for (const button of alignmentButtons) {
        const axis = button.dataset.horizontal ? 'horizontal' : 'vertical';
        button.addEventListener('click', () => {
            if (button.disabled) return;
            const reset = axis === 'horizontal' && button.getAttribute('aria-pressed') === 'true';
            applyFormat(axis, reset ? 'general' : button.dataset[axis]);
        });
    }
    percentStyle.addEventListener('click', () => {
        if (!percentStyle.disabled) applyFormat('numberFormat', 'percent');
    });
    bindFontPicker(fontInputs.fontName, 'Default', () => prepareFormatChoice(fontMenus.fontName, name => {
        if (validFontName(name)) applyFormat('fontName', name);
    }));
    bindFormatMenu(fontMenus.fontSize, 'font-size-menu',
        [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 36, 48, 72].map(size => [size, size + ' pt']),
        () => Number(fontInputs.fontSize.value), size => applyFormat('fontSize', size));
    bindFormatMenu(currencyButton, 'currency-menu',
        Object.entries(currencyNames).map(([code, name]) => [code, code + ' · ' + name]),
        () => element('currency-code').textContent, currency => applyFormat('numberFormat', { currency }));
    groupDigits.addEventListener('click', () => {
        if (!groupDigits.disabled) applyFormat('numberFormat', { grouped: groupDigits.getAttribute('aria-pressed') !== 'true' });
    });
    for (const [button, step] of [[increaseDecimal, 1], [decreaseDecimal, -1]]) {
        button.addEventListener('click', () => {
            if (!button.disabled) applyFormat('numberFormat', { step });
        });
    }
    for (const [property, input] of Object.entries(fontInputs)) {
        let target;
        function commitFont() {
            const changedSelection = target && (target.sheet !== model.sheet?.name || target.selection !== rangeLabel(bounds()));
            target = undefined;
            delete input.dataset.editing;
            if (changedSelection) {
                updateFormatControls();
                return;
            }
            const size = property === 'fontSize';
            const value = size ? Number(input.value) : input.value.trim();
            if (size ? input.validity.badInput || !validFontSize(value) : !validFontName(value)) {
                setNotice(size ? 'Enter a size from 1 to 409 points, or clear the size to reset it.'
                    : 'Enter a plain font name of up to 128 characters, or clear the name to reset it.');
            } else if (!input.disabled) applyFormat(property, value);
            updateFormatControls();
        }
        input.addEventListener('input', () => {
            target = { sheet: model.sheet.name, selection: rangeLabel(bounds()) };
            input.dataset.editing = 'true';
        });
        input.addEventListener('change', commitFont);
        input.addEventListener('keydown', event => {
            if (event.isComposing) return;
            if (event.altKey && event.key === 'ArrowDown') {
                event.preventDefault();
                fontMenus[property].click();
            } else if (event.key === 'Enter') {
                event.preventDefault();
                commitFont();
                input.select();
            } else if (event.key === 'Escape') {
                target = undefined;
                delete input.dataset.editing;
                updateFormatControls();
            }
        });
        resetFontButtons[property].addEventListener('click', () => applyFormat(property, defaultFormat[property]));
    }
    noFillButton.addEventListener('click', () => {
        if (!noFillButton.disabled) applyFormat('fill', 'none');
    });
    for (const { property, input, button } of colorTools) {
        const applyColor = () => {
            const value = input.value.toUpperCase();
            if (!input.disabled && hexColor.test(value)) applyFormat(property, value);
            updateFormatControls();
        };
        input.addEventListener('change', applyColor);
        button.addEventListener('click', applyColor);
    }

    // Reset any uncommitted fields when the toolbar opens the panel again.
    formatToolsButton.addEventListener('click', () => updateFormatControls());
    formatToolsButton.addEventListener('keydown', event => {
        if (event.key === 'ArrowDown') updateFormatControls();
    });
    bindFormatInput(numberCodeInput, element('apply-number-code'), 'numberFormat',
        code => validNumberCode(code) ? { numberCode: code } : undefined,
        'Use up to 64 characters and 8 decimal places. Try #,##0.00, 0.0%, 0" kg" or dd mmm yyyy.');
    bindFormatInput(indentInput, element('apply-indent'), 'indent',
        text => text && Number.isInteger(Number(text)) && Number(text) >= 0 && Number(text) <= 250 ? Number(text) : undefined,
        'Enter a whole indent level from 0 to 250.');
    borderEdge.addEventListener('change', () => updateFormatControls(true));
    borderStyle.addEventListener('change', updateBorderActions);
    applyBorder.addEventListener('click', () => {
        const style = borderStyle.value;
        if (applyBorder.disabled || !borderProperties.includes(borderEdge.value)) return;
        if (style === 'none') applyFormat(borderEdge.value, noBorder);
        else if (Object.hasOwn(borderStrokes, style) && hexColor.test(borderColor.value))
            applyFormat(borderEdge.value, { style, color: borderColor.value.toUpperCase() });
    });
    numberFormat.addEventListener('change', () => {
        if (!numberFormat.disabled && numberFormat.value === 'edit-custom') {
            if (formatPanel.hidden) {
                formatToolsButton.focus();
                formatToolsButton.click();
            }
            numberCodeInput.focus();
            numberCodeInput.select();
        } else if (!numberFormat.disabled && (numberFormat.value === 'general' || numberFormat.value === 'date' ||
            decimalPresets.has(numberFormat.value))) {
            applyFormat('numberFormat', numberFormat.value);
        }
        updateFormatControls();
    });
}
