import { bindFontPicker } from '../editor-fonts.js';
import { canEditSelection, selectionTarget, worksheetDialogOpen } from './actions.js';
import { address, rangeLabel } from './addresses.js';
import { record } from './cells.js';
import { openSelectedChartCommand } from './charts.js';
import { changeNumberPreset, dateEntry } from './display.js';
import { setNotice } from './draft.js';
import {
    alignments, applyBorder, borderColor, borderEdge, borderStyle, chartLayer, colorTools, currencyButton,
    decreaseDecimal, element, fontInputs, fontMenus, formatError, formatPanel, formatToggles, formatToolsButton,
    grid, groupDigits, hyperlinkButton, increaseDecimal, indentInput, noFillButton, numberCodeInput, numberFormat,
    resetFontButtons, sortAscending, sortDescending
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
import { startStructure } from './structure.js';

export function openFormatInspector(focusNode) {
    if (window.CellBridgeSidePanel?.isOpen() && !window.CellBridgeSidePanel.isOpen('sheets-format') && !authoring.applying) {
        if (!window.CellBridgeSidePanel.close({ restoreFocus: false })) return;
    }
    if (formatToolsButton.disabled) return;
    updateFormatControls();
    if (window.CellBridgeSidePanel) {
        formatToolsButton.setAttribute('aria-expanded', 'true');
        window.CellBridgeSidePanel.open({
            id: 'sheets-format',
            title: 'Format & borders',
            content: formatPanel,
            restoreFocus: () => grid,
            onClose: () => {
                formatPanel.hidden = true;
                formatError.hidden = true;
                formatToolsButton.setAttribute('aria-expanded', 'false');
            },
        });
        window.CellBridgeColors?.bind?.(formatPanel);
        if (focusNode && !focusNode.disabled) {
            focusNode.focus({ preventScroll: true });
            focusNode.select?.();
        }
    } else {
        formatPanel.hidden = false;
        formatToolsButton.setAttribute('aria-expanded', 'true');
        focusNode?.focus?.();
    }
}

export function openWorksheetHelp() {
    const help = element('worksheet-help');
    if (!help) return;
    if (window.CellBridgeSidePanel) {
        window.CellBridgeSidePanel.open({
            id: 'sheets-help',
            title: 'Worksheet help',
            content: help,
            restoreFocus: () => grid,
            onClose: () => {
                help.hidden = true;
            },
        });
    } else {
        help.showPopover?.();
    }
}

export function applyBorderPreset(preset) {
    if (!canEditSelection() || worksheetDialogOpen() || authoring.applying || !finishSelectionEdit()) return false;
    setNotice();
    const range = bounds();
    const { top, bottom, left, right } = range;
    const stroke = preset === 'clear' ? noBorder : { style: 'thin', color: (borderColor.value || '#1D2736').toUpperCase() };
    function* changes() {
        for (let row = top; row <= bottom; row++) {
            for (let column = left; column <= right; column++) {
                const cellAddress = address({ row, column });
                const entry = entryAt(model.sheet, cellAddress);
                if (readOnlyCell(model.sheet, cellAddress) || validationAt(model.sheet, cellAddress)) {
                    setNotice('The selection includes read-only cell ' + cellAddress + '.');
                    yield null;
                    return;
                }
                const next = { ...entry.format };
                let changed = false;
                const setEdge = prop => {
                    if (entry.format[prop]?.style === 'unsupported') {
                        setNotice('Use Excel to change the unsupported border in ' + cellAddress + '.');
                        return false;
                    }
                    if (!sameFormatValue(next[prop], stroke)) {
                        next[prop] = stroke;
                        changed = true;
                    }
                    return true;
                };
                const edges = [];
                if (preset === 'all' || preset === 'clear') edges.push('borderTop', 'borderRight', 'borderBottom', 'borderLeft');
                else if (preset === 'outer') {
                    if (row === top) edges.push('borderTop');
                    if (row === bottom) edges.push('borderBottom');
                    if (column === left) edges.push('borderLeft');
                    if (column === right) edges.push('borderRight');
                } else if (preset === 'inner') {
                    if (row > top) edges.push('borderTop');
                    if (row < bottom) edges.push('borderBottom');
                    if (column > left) edges.push('borderLeft');
                    if (column < right) edges.push('borderRight');
                } else if (preset === 'horizontal') {
                    if (row > top) edges.push('borderTop');
                    if (row < bottom) edges.push('borderBottom');
                } else if (preset === 'top' && row === top) edges.push('borderTop');
                else if (preset === 'bottom' && row === bottom) edges.push('borderBottom');
                else if (preset === 'left' && column === left) edges.push('borderLeft');
                else if (preset === 'right' && column === right) edges.push('borderRight');

                for (const prop of edges) {
                    if (!setEdge(prop)) { yield null; return; }
                }
                if (changed) yield { address: cellAddress, entry: { ...entry, format: next } };
            }
        }
    }
    const applied = record(changes());
    grid.focus({ preventScroll: true });
    return applied;
}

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
        if (event.isComposing) return;
        if (event.key === 'Enter') {
            event.preventDefault();
            commit();
        } else if (event.key === 'Escape') {
            const previous = input.value;
            const hadError = !formatError.hidden;
            formatError.hidden = true;
            input.blur();
            updateFormatControls();
            if (hadError || input.value !== previous) {
                event.preventDefault();
                event.stopPropagation();
            }
        }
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

    // Reset any uncommitted fields when the format inspector opens.
    formatToolsButton.addEventListener('click', () => openFormatInspector());
    formatToolsButton.addEventListener('keydown', event => {
        if (event.key === 'ArrowDown') openFormatInspector();
    });

    const percentButton = element('percent-format');
    percentButton?.addEventListener('click', () => {
        if (!percentButton.disabled) applyFormat('numberFormat', 'percent');
    });

    const makeIcon = paths => {
        const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
        svg.setAttribute('viewBox', '0 0 24 24');
        svg.setAttribute('aria-hidden', 'true');
        for (const attrs of paths) {
            const path = document.createElementNS(svg.namespaceURI, 'path');
            for (const [k, v] of Object.entries(attrs)) path.setAttribute(k, v);
            svg.append(path);
        }
        return svg;
    };

    // Visual 3x3 Borders picker popover (Rule 2 & Rule 3).
    const bordersButton = element('borders-button');
    if (bordersButton) {
        const faint = { d: 'M4 4h16v16H4zM4 12h16M12 4v16', 'stroke-dasharray': '2 2', opacity: '0.35' };
        const presets = [
            ['all', 'All borders', [{ d: 'M4 4h16v16H4zM4 12h16M12 4v16' }]],
            ['outer', 'Outer borders', [faint, { d: 'M4 4h16v16H4z', 'stroke-width': '2' }]],
            ['inner', 'Inner borders', [faint, { d: 'M4 12h16M12 4v16', 'stroke-width': '2' }]],
            ['top', 'Top border', [faint, { d: 'M4 4h16', 'stroke-width': '2.2' }]],
            ['bottom', 'Bottom border', [faint, { d: 'M4 20h16', 'stroke-width': '2.2' }]],
            ['left', 'Left border', [faint, { d: 'M4 4v16', 'stroke-width': '2.2' }]],
            ['right', 'Right border', [faint, { d: 'M20 4v16', 'stroke-width': '2.2' }]],
            ['horizontal', 'Inner horizontal borders', [faint, { d: 'M4 12h16', 'stroke-width': '2.2' }]],
            ['clear', 'Clear borders', [faint, { d: 'M5 19 19 5', 'stroke-width': '1.8' }]],
        ];
        const openBorders = () => {
            const menu = window.CellBridgeMenu;
            if (!menu || bordersButton.disabled) return;
            if (bordersButton.getAttribute('aria-expanded') === 'true') return menu.close(true);
            bordersButton.setAttribute('aria-expanded', 'true');
            menu.open({
                id: 'sheets-borders-menu',
                anchor: bordersButton,
                label: 'Borders',
                columns: 3,
                grid: true,
                restoreFocusOnRun: false,
                items: presets.map(([key, label, paths]) => ({
                    label, title: label, icon: makeIcon(paths),
                    run: () => applyBorderPreset(key),
                })),
                onClose: () => bordersButton.setAttribute('aria-expanded', 'false'),
            });
        };
        bordersButton.addEventListener('click', openBorders);
        bordersButton.addEventListener('keydown', event => {
            if (event.key === 'ArrowDown' && !event.isComposing && !event.ctrlKey && !event.metaKey) {
                event.preventDefault();
                openBorders();
            }
        });
    }

    // Visual Alignment H/V pickers.
    const alignHButton = element('align-h-button');
    if (alignHButton) {
        const choices = [
            ['general', 'Auto', [{ d: 'M4 6h16M4 12h10M10 18h10' }]],
            ['left', 'Align left', [{ d: 'M3 5h18M3 10h11M3 15h18M3 20h11' }]],
            ['center', 'Center', [{ d: 'M3 5h18M6.5 10h11M3 15h18M6.5 20h11' }]],
            ['right', 'Align right', [{ d: 'M3 5h18m-11 5h11M3 15h18m-11 5h11' }]],
            ['justify', 'Justify', [{ d: 'M3 5h18M3 10h18M3 15h18M3 20h18' }]],
        ];
        const openAlignH = () => {
            const menu = window.CellBridgeMenu;
            if (!menu || alignHButton.disabled) return;
            if (alignHButton.getAttribute('aria-expanded') === 'true') return menu.close(true);
            alignHButton.setAttribute('aria-expanded', 'true');
            menu.open({
                id: 'sheets-align-h-menu',
                anchor: alignHButton,
                label: 'Horizontal alignment',
                restoreFocusOnRun: false,
                items: choices.map(([value, label, paths]) => ({
                    label, icon: makeIcon(paths), current: alignments.horizontal.value === value,
                    run: () => { applyFormat('horizontal', value); updateFormatControls(); },
                })),
                onClose: () => alignHButton.setAttribute('aria-expanded', 'false'),
            });
        };
        alignHButton.addEventListener('click', openAlignH);
        alignHButton.addEventListener('keydown', event => {
            if (event.key === 'ArrowDown' && !event.isComposing && !event.ctrlKey && !event.metaKey) {
                event.preventDefault();
                openAlignH();
            }
        });
    }

    const alignVButton = element('align-v-button');
    if (alignVButton) {
        const choices = [
            ['top', 'Align top', [{ d: 'M4 5h16M12 9v10M8 13l4-4 4 4' }]],
            ['center', 'Align middle', [{ d: 'M4 12h16M12 4v6M9 7l3 3 3-3M12 20v-6M9 17l3-3 3 3' }]],
            ['bottom', 'Align bottom', [{ d: 'M4 19h16M12 5v10M8 11l4 4 4-4' }]],
        ];
        const openAlignV = () => {
            const menu = window.CellBridgeMenu;
            if (!menu || alignVButton.disabled) return;
            if (alignVButton.getAttribute('aria-expanded') === 'true') return menu.close(true);
            alignVButton.setAttribute('aria-expanded', 'true');
            menu.open({
                id: 'sheets-align-v-menu',
                anchor: alignVButton,
                label: 'Vertical alignment',
                restoreFocusOnRun: false,
                items: choices.map(([value, label, paths]) => ({
                    label, icon: makeIcon(paths), current: alignments.vertical.value === value,
                    run: () => { applyFormat('vertical', value); updateFormatControls(); },
                })),
                onClose: () => alignVButton.setAttribute('aria-expanded', 'false'),
            });
        };
        alignVButton.addEventListener('click', openAlignV);
        alignVButton.addEventListener('keydown', event => {
            if (event.key === 'ArrowDown' && !event.isComposing && !event.ctrlKey && !event.metaKey) {
                event.preventDefault();
                openAlignV();
            }
        });
    }

    const sortButton = element('sort-button');
    if (sortButton) {
        const openSort = () => {
            const menu = window.CellBridgeMenu;
            if (!menu || sortButton.disabled) return;
            if (sortButton.getAttribute('aria-expanded') === 'true') return menu.close(true);
            sortButton.setAttribute('aria-expanded', 'true');
            menu.open({
                id: 'sheets-sort-menu',
                anchor: sortButton,
                label: 'Sort',
                restoreFocusOnRun: false,
                items: [
                    { label: 'Sort A → Z (ascending)', disabled: sortAscending.disabled, run: () => sortAscending.click() },
                    { label: 'Sort Z → A (descending)', disabled: sortDescending.disabled, run: () => sortDescending.click() },
                ],
                onClose: () => sortButton.setAttribute('aria-expanded', 'false'),
            });
        };
        sortButton.addEventListener('click', openSort);
        sortButton.addEventListener('keydown', event => {
            if (event.key === 'ArrowDown' && !event.isComposing && !event.ctrlKey && !event.metaKey) {
                event.preventDefault();
                openSort();
            }
        });
    }

    const chartQuickButton = element('chart-quick-button');
    chartQuickButton?.addEventListener('click', () => {
        if (chartQuickButton.disabled) return;
        if (chartLayer.querySelector('.chart-selected')) openSelectedChartCommand('updateChart', undefined, chartQuickButton);
        else startStructure('addChart', selectionTarget(), chartQuickButton);
    });

    const toolbarLinkButton = element('toolbar-link-button');
    toolbarLinkButton?.addEventListener('click', () => {
        if (!toolbarLinkButton.disabled && !hyperlinkButton.disabled) hyperlinkButton.click();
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
            openFormatInspector(numberCodeInput);
        } else if (!numberFormat.disabled && (numberFormat.value === 'general' || numberFormat.value === 'date' ||
            decimalPresets.has(numberFormat.value))) {
            applyFormat('numberFormat', numberFormat.value);
        }
        updateFormatControls();
    });
}
