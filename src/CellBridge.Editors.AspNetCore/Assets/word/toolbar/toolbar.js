import { bindFontPicker } from '../../editor-fonts.js';
import { cellWritable, drafts, editing, writeBlocked } from '../access.js';
import { byId, controls, linkDialog, setControlAttribute } from '../controls.js';
import { activeMark, activeValue, changeParagraph, editableSelection, formatCommand, mixedValue } from '../document/commands.js';
import { updateExport } from '../document/export.js';
import { headingSizes, highlightColors, paragraphGeometry, sameSpacing, settingLocks, validSpacing } from '../document/format.js';
import { schema } from '../document/schema.js';
import { nativeFormattingTargetIsProtected, protectedFormattingTarget, protectedPreview } from '../document/selection.js';
import { protectedHeadings, updateCurrentHeading } from '../outline.js';
import { updateHistoryButtons } from '../save/history.js';
import { view } from '../session.js';
import { updateAuthoringToolbar } from '../tables/selection.js';
import { updateClipboard } from './clipboard.js';
import { closeLink, currentLinkTarget } from './links.js';
import { formatPainter, setFormatPainter } from './painter.js';
import { updateParagraphFields } from './paragraph.js';
import { toolbarPicker } from './picker.js';
import { protectedStyleBlock, updateStyle } from './style-gallery.js';

let nativeFormattingTargetProtected = false;
const pointSizes = [...controls.size.options].map(option => Number(option.value)).filter(value => value > 0);

function nextSize(grow) {
    const current = parseFloat(controls.size.selectedOptions[0]?.textContent);
    return grow ? pointSizes.find(size => size > current) : pointSizes.findLast(size => size < current);
}

export function stepFontSize(grow) {
    const size = nextSize(grow);
    if (size && !controls.size.disabled && !writeBlocked() && !view.composing) {
        formatCommand({ size })(view.state, view.dispatch);
    }
}

function updateSelect(select, value, inherited, unit = '') {
    const mixed = value === mixedValue || (value === null && inherited === mixedValue);
    const source = mixed ? 'mixed' : value === null ? 'inherited' : 'explicit';
    const label = select.getAttribute('aria-label');
    const reset = select.options[0];
    const resetText = source === 'inherited' ? `${inherited}${unit}` : unit ? 'Use style size' : 'Use style font';
    if (reset.textContent !== resetText) reset.textContent = resetText;
    setControlAttribute(select, 'data-source', source);
    if (mixed) {
        select.selectedIndex = 1;
    } else {
        select.value = String(value ?? '');
        // The document may use a font or fractional point size outside the preset list.
        if (select.selectedIndex === -1) {
            const option = new Option(`${value}${unit}`, String(value));
            select.querySelector('[data-imported]')?.remove();
            option.dataset.imported = '';
            select.lastElementChild.append(option);
            option.selected = true;
        }
    }
    const description = mixed ? 'Mixed values' : source === 'inherited'
        ? `${inherited}${unit} inherited from the paragraph style`
        : `${value}${unit} applied directly. Choose "${resetText}" to reset.`;
    setControlAttribute(select, 'title', `${label}: ${description}`);
    setControlAttribute(select, 'aria-description', description);
}

function inheritedTypography(blocks, property) {
    function value({ style, list, layout } = {}) {
        const imported = layout?.paragraph?.[property];
        if (imported != null) return imported;
        // Lists render as paragraphs regardless of the underlying paragraph style.
        const heading = !list && headingSizes[style];
        if (property === 'size') return heading || 12;
        if (property === 'color') return heading ? '#204d80' : !list && style === 'quote' ? '#495c75' : '#14171c';
        return 'Aptos';
    }
    const first = value(blocks[0]?.block.attrs);
    return blocks.every(({ block }) => value(block.attrs) === first) ? first : mixedValue;
}

function updateHighlight(state) {
    const value = state ? activeValue(state, schema.marks.highlight, 'none') : 'none';
    const chosen = highlightPicker.setSelected(option => option.dataset.highlight === value);
    const name = value === mixedValue ? 'Mixed colors' : chosen?.getAttribute('aria-label') ??
        (value === 'none' ? 'No color' : value.replace(/([a-z])([A-Z])/g, '$1 $2').toLowerCase());
    setControlAttribute(controls.highlight, 'aria-description', name);
    setControlAttribute(controls.highlight, 'title', `Text highlight color: ${name}`);
    setControlAttribute(controls.highlight, 'data-value', value === mixedValue ? 'mixed' : value);
    controls.highlight.style.setProperty('--highlight-color', highlightColors[value] ?? '');
}

function inheritedSpacing({ style, list, layout }) {
    const paragraph = paragraphGeometry({ layout });
    if (validSpacing(paragraph?.exactLineHeight)) return `Exactly ${paragraph.exactLineHeight} pt from style`;
    if (validSpacing(paragraph?.minimumLineHeight)) return `At least ${paragraph.minimumLineHeight} pt from style`;
    if (validSpacing(paragraph?.lineHeight)) return `${Number(paragraph.lineHeight.toFixed(3))} from style`;
    // The fallback is a browser line height, not an explicit setting in the file.
    return !list && style?.startsWith('heading') ? '1.2 in browser' : '1.35 in browser';
}

function updateSpacing(blocks) {
    const first = blocks[0]?.block.attrs ?? {};
    const locked = blocks.some(({ block }) => block.attrs.settingLocks & settingLocks.line);
    const inherited = !first.lineRule && first.lineSpacing == null;
    let label = inherited ? inheritedSpacing(first) : '';
    const mixed = blocks.some(({ block }) => !sameSpacing(block.attrs, first) ||
        inherited && inheritedSpacing(block.attrs) !== label);
    for (const option of byId('spacing-options').children) setControlAttribute(option, 'aria-disabled', locked);
    const selected = spacingPicker.setSelected(option => !locked && !mixed && (inherited
        ? option.dataset.spacing === 'inherit' : Number(option.dataset.spacing) === first.lineSpacing));
    let description = label;
    if (locked) {
        label = 'Imported';
        description = 'Imported line spacing';
    } else if (mixed) {
        label = 'Mixed';
        description = 'Mixed line spacing';
    } else if (first.lineRule) {
        const rule = first.lineRule === 'exact' ? 'exactly' : 'at least';
        const value = `${first.lineTwips / 20} pt`;
        label = `${first.lineRule === 'exact' ? 'Exactly' : 'At least'} ${value}`;
        description = `Imported line spacing, ${rule} ${value}`;
    } else if (first.lineSpacing != null) {
        label = String(first.lineSpacing);
        description = selected ? `${label} lines` : `Imported line spacing, ${label} lines`;
    }
    if (spacingValue.textContent !== label) spacingValue.textContent = label;
    controls.spacing.toggleAttribute('data-inherited', !locked && !mixed && inherited);
    setControlAttribute(controls.spacing, 'aria-description', description);
    setControlAttribute(controls.spacing, 'title', selected ? `Line spacing: ${description}` : description);
}

export function updateMarkButtons(state, enabled) {
    for (const button of controls.marks) {
        button.disabled = !enabled;
        setControlAttribute(button, 'aria-pressed', enabled ? activeMark(state, schema.marks[button.dataset.mark]) : false);
    }
}

export function updateToolbar() {
    const { state } = view;
    const focusedHeading = protectedHeadings.get(protectedPreview(document.activeElement));
    const blocks = focusedHeading ? [{ block: focusedHeading }] : editableSelection(state);
    const enabled = editing.canEdit && !focusedHeading && blocks.length > 0;
    const marksEnabled = enabled && !protectedFormattingTarget(state);
    const layoutEnabled = marksEnabled && !writeBlocked();
    controls.painter.disabled = !layoutEnabled || Boolean(drafts.review || drafts.comment || drafts.object);
    if (formatPainter && (controls.painter.disabled || formatPainter.doc !== state.doc)) setFormatPainter(null);
    updateHistoryButtons();
    updateClipboard();
    updateExport();
    updateStyle(blocks, enabled, layoutEnabled);
    if (drafts.object?.rich) updateMarkButtons(drafts.object.rich.state, cellWritable(drafts.object));
    else updateMarkButtons(state, marksEnabled);
    for (const button of controls.scripts) {
        button.disabled = !layoutEnabled;
        const mark = schema.marks.verticalAlign.create({ value: button.id });
        setControlAttribute(button, 'aria-pressed', marksEnabled ? activeMark(state, mark) : false);
    }
    controls.link.disabled = !layoutEnabled || blocks.some(({ block }) => block.attrs.notes?.length);
    if (linkDialog.open && (controls.link.disabled || !currentLinkTarget(state))) closeLink(false);
    for (const button of controls.alignments) {
        button.disabled = !enabled;
        setControlAttribute(button, 'aria-pressed', enabled && blocks.every(({ block }) => block.attrs.align === button.dataset.align));
    }
    for (const control of [controls.font, controls.size, controls.color, controls.clear, controls.highlight]) {
        control.disabled = !marksEnabled;
    }
    byId('font-family-button').disabled = !marksEnabled || !window.CellBridgeMenu;
    controls.spacing.disabled = !layoutEnabled;
    updateParagraphFields(blocks, layoutEnabled);
    const hasLockedIndent = blocks.some(({ block }) => block.attrs.settingLocks & settingLocks.leftTwips);
    controls.increaseIndent.disabled = controls.decreaseIndent.disabled = !layoutEnabled || hasLockedIndent;
    controls.pageBreak.disabled = !layoutEnabled || !state.selection.$from.parent.isTextblock ||
        Boolean(state.selection.$from.parent.attrs.settingLocks & settingLocks.pageBreakBefore);
    const direct = mark => focusedHeading ? null : activeValue(state, mark);
    updateSelect(controls.font, direct(schema.marks.font), inheritedTypography(blocks, 'font'));
    updateSelect(controls.size, direct(schema.marks.size), inheritedTypography(blocks, 'size'), ' pt');
    controls.grow.disabled = !layoutEnabled || !nextSize(true);
    controls.shrink.disabled = !layoutEnabled || !nextSize(false);
    const color = direct(schema.marks.color) ?? inheritedTypography(blocks, 'color');
    controls.color.value = color === mixedValue ? '#000000' : color;
    controls.color.parentElement.toggleAttribute('data-mixed', color === mixedValue);
    setControlAttribute(controls.color.parentElement, 'title', color === mixedValue ? 'Mixed text colors' : `Text color: ${color}`);
    controls.color.parentElement.style.setProperty('--text-color', controls.color.value);
    updateHighlight(focusedHeading ? null : state);
    updateSpacing(blocks);
    for (const [list, button] of [['bullet', controls.bullet], ['ordered', controls.ordered]]) {
        button.disabled = !marksEnabled;
        setControlAttribute(button, 'aria-pressed', marksEnabled && blocks.every(({ block }) => block.attrs.list === list));
    }
    controls.findToggle.disabled = controls.navigation.disabled = false;
    controls.replaceToggle.disabled = !editing.canEdit || writeBlocked() || Boolean(drafts.object);
    updateAuthoringToolbar();
    updateCurrentHeading(state, focusedHeading);
}

export const paragraphSettings = byId('paragraph-settings');
const spacingValue = byId('spacing-value');

function updateNativeFormattingTarget(event) {
    if (!view) return;
    const protectedTarget = nativeFormattingTargetIsProtected();
    if (protectedTarget === nativeFormattingTargetProtected &&
        !(event.type === 'focusin' && (protectedStyleBlock || protectedHeadings.has(event.target) ||
            protectedHeadings.has(event.relatedTarget)))) return;
    nativeFormattingTargetProtected = protectedTarget;
    updateToolbar();
}

let highlightPicker;
export let spacingPicker;

export function bindToolbarPickers() {
    bindFontPicker(controls.font, 'Use style font');
    highlightPicker = toolbarPicker(controls.highlight, option => {
        formatCommand({ highlight: option.dataset.highlight })(view.state, view.dispatch);
    }, 4);

    spacingPicker = toolbarPicker(controls.spacing, option =>
        changeParagraph('lineSpacing', option.dataset.spacing === 'inherit' ? null : Number(option.dataset.spacing)),
        1, paragraphSettings);
    for (const swatch of byId('highlight-options').querySelectorAll('.highlight-swatch')) {
        swatch.style.setProperty('--swatch-color', highlightColors[swatch.dataset.highlight]);
    }
}

export function bindFormattingSelection() {
    document.addEventListener('selectionchange', updateNativeFormattingTarget);
    document.addEventListener('focusin', updateNativeFormattingTarget);
}
