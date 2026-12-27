import { filterArrowWidth, hasFilterArrow, linkShortcut } from './actions.js';
import { address, cellId, parseAddress } from './addresses.js';
import { cellDisplay, displayedResult, updatingFormulaMessage } from './display.js';
import { element } from './elements.js';
import {
    conditionalRangeContains, hasFormulaOutput, matchesComparison, originalFormat, sameFormatValue,
    validationAt
} from './entries.js';
import {
    borderProperties, borderStrokes, decoration, defaultFormat, fitNumber, formattedValue, generalNumber,
    hexColor
} from './format.js';
import { baseFont, cellTextContext, frozenColumns, frozenRows, gridFontFamily, leftOf, topOf, zoom } from './geometry.js';
import { edits, inputState, model } from './state.js';

export const renderedRows = new Map();

const renderedFormats = new WeakMap();
const renderedDisplays = new WeakMap();
const hiddenGridlines = { right: new WeakSet(), bottom: new WeakSet() };
let gridlinesChanged = false;
export const conditionalStats = new Map();

const serifFonts = /^(?:cambria|georgia|times new roman|garamond|book antiqua|palatino linotype)$/i;
const monospaceFonts = /^(?:consolas|courier new|lucida console)$/i;

const fontFamilies = new Map();
let lastFont;

function cellTextWidth(cell) {
    if (!cellTextContext) return () => 0;
    const { style } = cell;
    return measureFont(
        style.getPropertyValue('--conditional-italic') || style.fontStyle || 'normal',
        style.getPropertyValue('--conditional-weight') || style.fontWeight || 'normal',
        style.fontSize || baseFont * zoom / 100 + 'px',
        style.fontFamily || gridFontFamily);
}

export function measureFont(italic, weight, size, family) {
    const font = `${italic} ${weight} ${size} ${family}`;
    if (font !== lastFont) {
        cellTextContext.font = font;
        lastFont = font;
    }
    return measureTextWidth;
}

function measureTextWidth(text) {
    return cellTextContext.measureText(text).width;
}

export function renderedCell({ row, column }) {
    return renderedRows.get(row)?.cells.get(column);
}

export function updateCellContent(cell, label, cellAddress, appearance, row, column) {
    const logical = cellDisplay(model.sheet, cellAddress);
    const display = displayedResult(logical, cellAddress);
    const updating = display !== logical;
    const { text, red } = formattedValue(display, model.sheet.date1904, appearance?.numberCode);
    const note = model.sheet.notes.get(cellAddress);
    const previous = renderedDisplays.get(cell);
    const sameResult = previous && previous.raw === display.raw && previous.rawType === display.rawType &&
        previous.numeric === display.numeric && previous.formulaOutput === display.formulaOutput;
    const changed = !sameResult || previous.updating !== updating || previous.resultState !== display.resultState ||
        previous.text !== text ||
        previous.format.numberFormat !== display.format.numberFormat || previous.format.fill !== display.format.fill;

    cell.classList.toggle('limited-result', Boolean(display.resultState));
    cell.classList.toggle('updating-result', updating);
    const invalid = edits.calculation?.sheets?.get(model.sheet.name)?.invalidFormulas.has(cellAddress);
    if (invalid) cell.setAttribute('aria-invalid', 'true');
    else cell.removeAttribute('aria-invalid');
    const color = red ? 'var(--conditional-color, #ff0000)' : '';
    if (label.style.color !== color) label.style.color = color;
    cell.classList.toggle('numeric', display.numeric);
    const conditional = model.sheet.conditionalFormats;
    const refreshConditional = conditional && (changed ||
        conditional.rangeRules.some(rule => conditionalRangeContains(rule, row, column)));
    // Keep the existing paint during the update without using the previous value in range statistics.
    if (refreshConditional && !(updating && sameResult)) applyConditionalFormatting(cell, logical, row, column);
    // A save returns fresh format objects even for cells whose layout hasn't changed.
    const before = previous?.format;
    const after = display.format;
    const layoutChanged = !before || before !== after && (before.fontName !== after.fontName ||
        before.fontSize !== after.fontSize || before.wrap !== after.wrap || before.indent !== after.indent ||
        before.horizontal !== after.horizontal || before.vertical !== after.vertical ||
        before.underline !== after.underline || before.strike !== after.strike ||
        borderProperties.some(key => !sameFormatValue(before[key], after[key])));
    if (layoutChanged) {
        applyTextFormat(cell, label, display.format);
        applyBorders(cell, appearance, before, after);
    }
    const formatChanged = applyCellFormat(cell, display.format, cellAddress, row, column);
    const filled = cell.classList.contains('has-fill') || cell.classList.contains('has-conditional-fill');
    renderedDisplays.set(cell, { ...display, text, cellAddress, updating, filled, note });
    if (previous && (filled !== previous.filled || layoutChanged)) gridlinesChanged = true;
    return changed || refreshConditional || formatChanged || layoutChanged || previous?.note !== note;
}

function applyCellFormat(cell, format, cellAddress, row, column) {
    const tablePaint = renderedRows.get(row)?.tablePaint?.find(({ left, right }) => left <= column && column <= right)?.paint;
    const headerColor = tablePaint?.color;
    const original = headerColor && originalFormat(model.sheet, cellAddress, model.sheet.cells.get(cellAddress));
    const headerBold = headerColor && !format.explicitNotBold && format.bold === original.bold;
    const bold = format.bold || headerBold ? 'bold' : '';
    const italic = format.italic ? 'italic' : '';
    const normal = model.sheet.defaultFormat;
    const usesDefaultColor = format.color === normal.color && (!format.hasColor || normal.hasColor);
    const color = headerColor && usesDefaultColor && format.color === original.color ? headerColor : format.color;
    const fill = format.fill === 'none' ? tablePaint?.fill : format.fill;
    const previous = renderedFormats.get(cell);
    if (bold === previous?.bold && italic === previous.italic && color === previous.color && fill === previous.fill) return false;
    if (bold !== (previous?.bold ?? '')) cell.style.fontWeight = bold;
    if (italic !== (previous?.italic ?? '')) cell.style.fontStyle = italic;
    if (color !== (previous?.color ?? defaultFormat.color)) {
        cell.classList.toggle('has-font-color', color !== defaultFormat.color);
        cell.style.color = color === defaultFormat.color ? '' : color;
    }
    if (fill !== previous?.fill) {
        const filled = hexColor.test(fill);
        cell.classList.toggle('has-fill', filled);
        if (filled) cell.style.setProperty('--cell-fill', fill);
        else cell.style.removeProperty('--cell-fill');
    }
    renderedFormats.set(cell, { bold, italic, color, fill });
    return true;
}

// Only the cell above or to the left draws a shared gridline. Match edges by
// sheet offsets so hidden dimensions collapse, but scrolled gaps stay gaps.
export function paintGridlines(force = false) {
    if (!force && !gridlinesChanged) return;
    gridlinesChanged = false;
    if (model.sheet?.layout?.showGridLines === false) return;
    const leftEdges = new Map(), topEdges = new Map();
    const unfilled = [];
    function add(edges, offset, start, end) {
        if (!edges.has(offset)) edges.set(offset, []);
        edges.get(offset).push({ start, end });
    }
    for (const [row, { cells, merges }] of renderedRows) {
        for (const [column, cell] of cells) {
            const merge = merges.find(item => item.anchor.column === column);
            const left = leftOf(column), top = topOf(row);
            const right = leftOf((merge?.right ?? column) + 1);
            const bottom = topOf((merge?.bottom ?? row) + 1);
            if (renderedDisplays.get(cell).filled) {
                add(leftEdges, left, top, bottom);
                add(topEdges, top, left, right);
            } else unfilled.push({ cell, left, top, right, bottom });
        }
    }
    for (const { cell, left, top, right, bottom } of unfilled) {
        paintEdge(cell, 'right', leftEdges.get(right), top, bottom);
        paintEdge(cell, 'bottom', topEdges.get(bottom), left, right);
    }
}

function paintEdge(cell, side, neighbors, start, end) {
    const hidden = hiddenGridlines[side];
    if (!neighbors && !hidden.has(cell)) return;
    const overlaps = edge => edge.start < end && edge.end > start;
    if (!neighbors?.some(overlaps)) {
        if (hidden.delete(cell)) {
            cell.classList.remove('hide-grid-' + side);
            cell.style.removeProperty('--grid-' + side);
        }
        return;
    }
    if (!hidden.has(cell)) {
        hidden.add(cell);
        cell.classList.add('hide-grid-' + side);
    }
    // A merged edge may touch both filled and unfilled cells. Paint only
    // the remaining segments, leaving inline borders in control.
    const property = '--grid-' + side;
    if (neighbors.some(edge => edge.start <= start && edge.end >= end) ||
        (side === 'right' ? cell.style.borderRight : cell.style.borderBottom)) {
        if (cell.style.getPropertyValue(property)) cell.style.removeProperty(property);
        return;
    }
    // A merge crossing a pane shrinks on scroll. Measure stops in its
    // scrolling portion from the far edge and clip them at the frozen pane.
    const pane = side === 'right' ? topOf(frozenRows) : leftOf(frozenColumns);
    const stop = offset => start < pane && offset > pane
        ? `max(${pane - start}px, 100% - ${end - offset}px)` : offset - start + 'px';
    const stops = neighbors.filter(overlaps).sort((a, b) => a.start - b.start).map(edge => {
        const from = stop(Math.max(start, edge.start));
        const to = stop(Math.min(end, edge.end));
        return `var(--grid-color) ${from}, transparent ${from} ${to}, var(--grid-color) ${to}`;
    });
    const direction = side === 'right' ? 'bottom' : 'right';
    const gradient = `linear-gradient(to ${direction}, ${stops.join(', ')})`;
    if (cell.style.getPropertyValue(property) !== gradient) cell.style.setProperty(property, gradient);
}

export function paintRowLabels(rendered) {
    if (!rendered) return;
    let nextColumn = -1;
    let emptyRight = 0;
    let nextTop, nextBottom;
    // A right-to-left pass finds contiguous empty space without reading DOM dimensions.
    for (let cell = rendered.node.lastElementChild; cell && cell !== rendered.header;
        cell = cell.previousElementSibling) {
        const label = cell.firstElementChild;
        const { raw, rawType, numeric, format, formulaOutput, text, cellAddress, updating, note } = renderedDisplays.get(cell);
        const { style } = cell;
        const column = Number(cell.dataset.column);
        const width = parseFloat(style.width);
        const link = model.sheet.internalLinks.get(cellAddress);
        const url = model.sheet.links.get(cellAddress);
        const noteLabel = note ? 'Note: ' + note : '';
        const wrap = label.classList.contains('wrap');
        const general = numeric && format.numberFormat === 'general' ? Number(raw) : undefined;
        const full = general === undefined ? text : generalNumber(general, 15);
        const measure = full ? cellTextWidth(cell) : null;
        const indent = style.paddingLeft || style.paddingRight;
        const padding = indent && measure ? 3 + parseFloat(indent) * measure('0') : 6;
        const leftBorder = parseFloat(style.borderLeftWidth) || 0;
        const rightBorder = parseFloat(style.borderRightWidth) || 1;
        const arrow = hasFilterArrow(rendered.row, column);
        const innerWidth = width - padding - leftBorder - rightBorder - (arrow ? filterArrowWidth : 0);
        const contentWidth = measure?.(full) ?? 0;
        const hasLineBreakOrTab = /[\t\r\n]/.test(full);
        const plain = !arrow && !numeric && !formulaOutput && !link && !url && format.fill === 'none' &&
            !cell.classList.contains('has-fill') && !cell.classList.contains('has-conditional-fill') &&
            !cell.hasAttribute('aria-rowspan') && !cell.hasAttribute('aria-colspan') &&
            (inputState.edit?.sheet !== model.sheet.name || inputState.edit.address !== cellAddress) && !validationAt(model.sheet, cellAddress);
        // The label stays inside the source cell's top and bottom border insets.
        const top = parseFloat(style.borderTopWidth) || 0;
        const bottom = parseFloat(style.borderBottomWidth) || 1;
        const adjacent = column + 1 === nextColumn && nextColumn !== frozenColumns && top === nextTop && bottom === nextBottom;
        const spill = plain && adjacent && !style.borderRight && !wrap && !indent &&
            (!style.textAlign || style.textAlign === 'left') &&
            [null, undefined, 'string', 'text'].includes(rawType) && !hasLineBreakOrTab;
        const extra = spill ? Math.max(0, Math.min(emptyRight, Math.ceil(contentWidth - innerWidth))) : 0;
        cell.classList.toggle('spilled-text', extra > 0);
        const labelWidth = extra > 0 ? 'calc(100% + ' + extra + 'px)' : '';
        if (label.style.width !== labelWidth) label.style.width = labelWidth;

        const shown = numeric && measure ? fitNumber(general, full, value => measure(value) <= innerWidth) : full;
        if (label.textContent !== shown) label.textContent = shown;
        const accessibleLabel = note ? [full, noteLabel].filter(Boolean).join('. ') : shown !== full ? full : null;
        if (cell.getAttribute('aria-label') !== accessibleLabel) {
            if (accessibleLabel === null) cell.removeAttribute('aria-label');
            else cell.setAttribute('aria-label', accessibleLabel);
        }
        const destination = link ? 'Go to ' + link.targetSheet + '!' + address(link.target)
            : url ? 'Web link (' + linkShortcut().label + ')' : '';
        const description = [updating ? updatingFormulaMessage : '', link ? destination + '. Press Enter to open.' : destination]
            .filter(Boolean).join(' ');
        if (cell.getAttribute('aria-description') !== (description || null)) {
            if (description) cell.setAttribute('aria-description', description);
            else cell.removeAttribute('aria-description');
        }
        const needsTitle = shown !== full || !wrap && (contentWidth > innerWidth + extra || hasLineBreakOrTab);
        const tooltip = needsTitle || note ? [needsTitle && full, destination, noteLabel].filter(Boolean).join('\n') : destination;
        if (cell.title !== tooltip) {
            if (tooltip) cell.title = tooltip;
            else cell.removeAttribute('title');
        }

        const blank = plain && raw === '' && [null, undefined, 'blank'].includes(rawType) &&
            !style.borderLeft && !style.borderRight;
        emptyRight = blank ? width + (adjacent ? emptyRight : 0) : 0;
        nextColumn = column;
        nextTop = top;
        nextBottom = bottom;
    }
}

export function tablePaintForRow(row) {
    const tables = model.sheet.styledTables;
    if (!tables.length) return undefined;
    const spans = [];
    for (const { top, bottom, left, right, header, stripe, body } of tables) {
        if (row < top || row > bottom) continue;
        const firstDataRow = top + (header ? 1 : 0);
        const paint = row < firstDataRow ? header : (row - firstDataRow) % 2 === 0 ? stripe ?? body : body;
        spans.push({ left, right, paint });
    }
    return spans.length ? spans : undefined;
}

function conditionalRangeStats(rule, percentile) {
    const cached = conditionalStats.get(rule);
    if (cached) return cached;

    let min = Infinity;
    let max = -Infinity;
    const values = percentile == null ? null : [];
    for (let row = rule.top; row <= rule.bottom; row++) {
        for (let column = rule.left; column <= rule.right; column++) {
            const display = cellDisplay(model.sheet, address({ row, column }));
            if (!display.numeric) continue;
            const value = Number(display.raw);
            min = Math.min(min, value);
            max = Math.max(max, value);
            values?.push(value);
        }
    }
    let midpoint;
    if (values?.length) {
        values.sort((a, b) => a - b);
        const rank = percentile / 100 * (values.length - 1);
        const lower = Math.floor(rank);
        const fraction = rank - lower;
        midpoint = values[lower] * (1 - fraction) + values[Math.ceil(rank)] * fraction;
    }
    const stats = { min, max, percentile: midpoint };
    conditionalStats.set(rule, stats);
    return stats;
}

function fractionBetween(number, min, max) {
    const scale = Number.isFinite(max - min) ? 1 : 0.5;
    return (number * scale - min * scale) / (max * scale - min * scale);
}

function dataBarLength(rule, number) {
    const { min, max } = conditionalRangeStats(rule);
    const { minLength, maxLength } = rule.dataBar;
    if (min === max) return maxLength;
    return minLength + fractionBetween(number, min, max) * (maxLength - minLength);
}

function colorScaleFill(rule, number) {
    const stops = rule.colorScale;
    const midpoint = stops.length === 3 ? stops[1] : undefined;
    const stats = rule.usesRangeValues
        ? conditionalRangeStats(rule, midpoint?.kind === 'percentile' ? midpoint.value : undefined)
        : undefined;
    const thresholds = stops.map(stop => stop.kind === 'num' ? stop.value : stats[stop.kind]);
    if (thresholds.some((value, index) => !Number.isFinite(value) || value < thresholds[index - 1])) return undefined;
    if (midpoint && number === thresholds[1]) return midpoint.color;
    if (number >= thresholds.at(-1)) return stops.at(-1).color;
    if (number <= thresholds[0]) return stops[0].color;
    const upper = midpoint && number > thresholds[1] ? 2 : 1;
    const fraction = fractionBetween(number, thresholds[upper - 1], thresholds[upper]);
    return '#' + stops[upper - 1].rgb.map((start, index) =>
        Math.round(start + fraction * (stops[upper].rgb[index] - start)).toString(16).padStart(2, '0')
    ).join('').toUpperCase();
}

function applyConditionalFormatting(cell, display, row, column) {
    let fill, color, bold, italic, bar;
    const text = !display.numeric && [null, undefined, 'string', 'text'].includes(display.rawType) ? display.raw : '';
    const number = display.numeric ? Number(display.raw) : undefined;
    let comparable;
    for (const rule of model.sheet.conditionalFormats.rules) {
        if (!conditionalRangeContains(rule, row, column)) continue;
        if (rule.dataBar) {
            if (number === undefined) continue;
            bar ??= rule;
        } else if (rule.colorScale) {
            if (number === undefined || fill && !rule.stopIfTrue) continue;
            const scaleFill = colorScaleFill(rule, number);
            if (!scaleFill) continue;
            fill ??= scaleFill;
        } else {
            if (rule.comparison
                ? number === undefined || !matchesComparison(number, rule.comparison)
                : !text || (comparable ??= text.toLowerCase()) !== rule.text) continue;
            fill ??= rule.fill;
            color ??= rule.color;
            bold ??= rule.bold;
            italic ??= rule.italic;
        }
        if (rule.stopIfTrue) break;
    }

    const hasStyle = Boolean(fill || color || bold != null || italic != null);
    if (hasStyle || cell.classList.contains('has-conditional-style')) {
        cell.classList.toggle('has-conditional-style', hasStyle);
        cell.classList.toggle('has-conditional-fill', Boolean(fill));
        cell.classList.toggle('has-conditional-color', Boolean(color));
        const properties = {
            '--conditional-fill': fill,
            '--conditional-color': color,
            '--conditional-weight': bold == null ? null : bold ? 'bold' : 'normal',
            '--conditional-italic': italic == null ? null : italic ? 'italic' : 'normal',
        };
        for (const [property, value] of Object.entries(properties)) {
            if (cell.style.getPropertyValue(property) !== (value ?? '')) cell.style.setProperty(property, value ?? '');
        }
    }
    if (bar || cell.classList.contains('has-data-bar')) {
        cell.classList.toggle('has-data-bar', Boolean(bar));
        if (bar) {
            const barColor = bar.dataBar.color;
            const width = dataBarLength(bar, number) + '%';
            if (cell.style.getPropertyValue('--data-bar-color') !== barColor) cell.style.setProperty('--data-bar-color', barColor);
            if (cell.style.getPropertyValue('--data-bar-width') !== width) cell.style.setProperty('--data-bar-width', width);
        } else {
            cell.style.removeProperty('--data-bar-color');
            cell.style.removeProperty('--data-bar-width');
        }
    }
}

function includeConditionalRangeCells(addresses, rangeRules) {
    const changed = new Set(addresses);
    const affected = new Set();
    for (const cellAddress of changed) {
        const position = parseAddress(cellAddress);
        if (!position) continue;
        for (const rule of rangeRules) {
            if (conditionalRangeContains(rule, position.row, position.column)) affected.add(rule);
        }
    }
    for (const rule of affected) {
        conditionalStats.delete(rule);
        for (const [row, { cells }] of renderedRows) {
            if (row < rule.top || row > rule.bottom) continue;
            for (const column of cells.keys()) {
                if (column >= rule.left && column <= rule.right) changed.add(address({ row, column }));
            }
        }
    }
    return changed;
}

export function refreshVisibleCells(addresses, calculationChanged) {
    const rangeRules = model.sheet?.conditionalFormats?.rangeRules;
    if (calculationChanged) {
        // Offscreen results can change the extrema used by visible conditional formats.
        conditionalStats.clear();
        addresses = new Set(addresses);
        const drafts = edits.pending.get(model.sheet?.name);
        for (const [row, { cells }] of renderedRows) {
            for (const column of cells.keys()) {
                const key = address({ row, column });
                const saved = model.sheet.cells.get(key);
                if (hasFormulaOutput(saved) && !saved.fixedImportedResult || drafts?.get(key)?.formula ||
                    rangeRules?.some(rule => conditionalRangeContains(rule, row, column))) addresses.add(key);
            }
        }
    } else if (rangeRules?.length) addresses = includeConditionalRangeCells(addresses, rangeRules);
    const affectedRows = new Set();
    for (const cellAddress of addresses) {
        const cell = element(cellId(cellAddress));
        if (!cell) continue;
        const row = Number(cell.dataset.row);
        const column = Number(cell.dataset.column);
        if (updateRenderedCell(cell, cellAddress, row, column)) affectedRows.add(row);
    }
    for (const row of affectedRows) paintRowLabels(renderedRows.get(row));
    paintGridlines();
}

export function updateRenderedCell(cell, cellAddress, row, column) {
    return updateCellContent(cell, cell.firstElementChild, cellAddress, appearanceAt(cellAddress, row, column), row, column);
}

export function appearanceIdAt({ cells, layout }, cellAddress, row, column) {
    const actual = cells.get(cellAddress);
    return (actual ? actual.appearanceId : layout?.rowAppearances?.[row + 1] ?? layout?.columnAppearances?.[column + 1]) ?? 0;
}

export function appearanceAt(cellAddress, row, column) {
    const style = model.sheet.layout?.appearances?.[appearanceIdAt(model.sheet, cellAddress, row, column)];
    const format = edits.pending.get(model.sheet.name)?.get(cellAddress)?.format;
    if (!format) return style;
    const original = originalFormat(model.sheet, cellAddress, model.sheet.cells.get(cellAddress));
    if (format === original) return style;
    let preview;
    for (const key of borderProperties) {
        if (!sameFormatValue(format[key], original[key])) {
            preview ??= { ...style };
            preview[key.slice(6).toLowerCase()] = borderCss(format[key]);
        }
    }
    return preview ?? style;
}

function borderCss({ style, color }) {
    return Object.hasOwn(borderStrokes, style) ? borderStrokes[style] + ' ' + (color ?? '#000000') : '';
}

export function fontFamily(format) {
    const fontName = format.fontName || model.sheet.defaultFormat.fontName;
    if (fontName && !fontFamilies.has(fontName)) {
        const fallback = serifFonts.test(fontName) ? 'serif' : monospaceFonts.test(fontName) ? 'monospace' : 'Carlito, sans-serif';
        fontFamilies.set(fontName, CSS.escape(fontName) + ', ' + fallback);
    }
    return fontFamilies.get(fontName) ?? '';
}

export function applyTextFormat(cell, label, format, scale = zoom) {
    const { indent } = format;
    const fontSize = format.fontSize || model.sheet.defaultFormat.fontSize;
    cell.style.fontFamily = fontFamily(format);
    cell.style.fontSize = fontSize ? fontSize * scale / 100 + 'pt' : '';
    label.style.textDecorationLine = decoration(format);
    cell.style.textAlign = format.horizontal === 'general' ? '' : format.horizontal;
    cell.dataset.vertical = format.vertical;
    label.classList.toggle('wrap', format.wrap);
    if (indent || cell.style.paddingRight || cell.style.paddingLeft) {
        const right = format.horizontal === 'right';
        cell.style.paddingRight = indent && right ? indent * 3 + 'ch' : '';
        cell.style.paddingLeft = indent && !right ? indent * 3 + 'ch' : '';
    }
}

export function applyBorders(cell, appearance, previous, format) {
    if (!appearance && !previous) return;
    for (const key of borderProperties) {
        if (previous && sameFormatValue(previous[key], format[key])) continue;
        const stroke = appearance?.[key.slice(6).toLowerCase()];
        if (stroke || previous) cell.style[key] = stroke || '';
    }
}
