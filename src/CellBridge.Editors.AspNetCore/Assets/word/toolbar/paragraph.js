import { drafts, editing, writeBlocked } from '../access.js';
import { byId, controls, linkDialog, paragraphDialog, setControlAttribute } from '../controls.js';
import { editableSelection, editParagraphLayout, mixedValue } from '../document/commands.js';
import {
    directParagraphSettings, maxTwips, minTwips, paragraphMeasures, pointSpacingRules, sameSpacing, settingLocks,
} from '../document/format.js';
import { protectedFormattingTarget } from '../document/selection.js';
import { updateHistoryButtons } from '../save/history.js';
import { changedParagraphFields, warnAboutDraft } from '../save/status.js';
import { view } from '../session.js';
import { paragraphSettings, spacingPicker } from './toolbar.js';

const paragraphForm = byId('paragraph-form');
const paragraphCancel = byId('paragraph-cancel');
const paragraphError = byId('paragraph-error');
const paragraphLineRule = byId('paragraph-line-rule');
const paragraphLineValue = byId('paragraph-line-value');
const paragraphPageBreak = byId('paragraph-page-break');
const paragraphFields = new Map(Object.entries(paragraphMeasures).map(([field, name]) => [field, byId('paragraph-' + name)]));
const ribbonFields = new Map(Object.entries(paragraphMeasures).map(([field, name]) => [field, byId('word-layout-' + name)]));
const ribbonSettings = byId('word-paragraph-settings');
let paragraphDialogTarget;

function bounds(input, name) {
    input.min = name === 'beforeTwips' || name === 'afterTwips' ? 0 : minTwips / 20;
    input.max = maxTwips / 20;
}

function units(input, scale) {
    return input.value === '' ? null : Math.sign(input.valueAsNumber) * Math.round(Math.abs(input.valueAsNumber) * scale) || 0;
}

function setRibbonField(input, name, blocks) {
    const first = blocks[0]?.block.attrs;
    const direct = first?.settings?.[name] ?? null;
    const inherited = ({ layout }) => (layout?.paragraph?.inherited ?? layout?.paragraph)?.[paragraphMeasures[name]];
    const fromStyle = first && inherited(first);
    const mixed = blocks.some(({ block: { attrs } }) =>
        (attrs.settings?.[name] ?? null) !== direct || direct == null && inherited(attrs) !== fromStyle);
    input.value = mixed || direct == null ? '' : direct / 20;
    setControlAttribute(input, 'placeholder', mixed ? 'Mixed' : Number.isFinite(fromStyle) ? fromStyle : 'Style');
    const locked = blocks.some(({ block }) => block.attrs.settingLocks & settingLocks[name]);
    input.disabled = ribbonSettings.disabled || locked;
    setControlAttribute(input, 'title', locked ? 'Imported setting' : mixed ? 'Mixed values. Enter a value to apply it to the selection.'
        : direct == null ? Number.isFinite(fromStyle) ? fromStyle + ' pt from style' : 'Use style'
            : 'Clear to use the paragraph style');
}

export function updateParagraphFields(blocks, enabled) {
    ribbonSettings.disabled = !enabled || Boolean(drafts.object);
    for (const [name, input] of ribbonFields) {
        // A selection transaction or a remote refresh must not retarget a pending edit.
        if (input !== document.activeElement || ribbonSettings.disabled) setRibbonField(input, name, blocks);
    }
}

function bindRibbonField(input, name) {
    bounds(input, name);
    let target;
    input.addEventListener('focus', () => { target = view.state; });
    const reset = () => {
        target = view.state;
        setRibbonField(input, name, editableSelection(target));
    };
    function commit() {
        const { state } = view;
        const blocks = editableSelection(state);
        if (input.disabled || drafts.object || paragraphDialog.open || linkDialog.open ||
            !editing.canEdit || writeBlocked() || view.composing || protectedFormattingTarget(state) ||
            target && (state.doc !== target.doc || !state.selection.eq(target.selection)) ||
            blocks.some(({ block }) => block.attrs.settingLocks & settingLocks[name])) {
            reset();
            return;
        }
        if (!input.reportValidity()) return;
        const value = units(input, 20);
        editParagraphLayout(attrs => ({
            ...attrs, settings: directParagraphSettings({ ...attrs.settings, [name]: value }),
        }));
        reset();
    }
    input.addEventListener('change', commit);
    input.addEventListener('blur', () => {
        reset();
        target = null;
    });
    input.addEventListener('keydown', event => {
        if (event.isComposing || !['Escape', 'Enter'].includes(event.key)) return;
        event.preventDefault();
        event.stopPropagation();
        if (event.key === 'Enter') {
            if (!input.reportValidity()) return;
            commit();
        } else reset();
        view.focus();
    });
}

function updateParagraphLineField() {
    const rule = paragraphLineRule.value;
    const points = pointSpacingRules.has(rule);
    const units = points ? 20 : 240;
    const enabled = !paragraphLineRule.disabled && (points || rule === 'multiple');
    byId('paragraph-line-field').hidden = !enabled;
    byId('paragraph-line-unit').textContent = points ? 'Amount (pt)' : 'Lines';
    paragraphLineValue.disabled = !enabled;
    paragraphLineValue.required = enabled;
    paragraphLineValue.min = 1 / units;
    paragraphLineValue.max = maxTwips / units;
}

export function openParagraphSettings(anchor = controls.spacing) {
    spacingPicker.close();
    if (paragraphDialog.open) {
        paragraphCancel.focus();
        return;
    }
    if (drafts.object) return;
    const { state } = view;
    if (!editing.canEdit || writeBlocked() || view.composing || protectedFormattingTarget(state)) return;
    const blocks = editableSelection(state).map(({ block }) => block.attrs);
    if (!blocks.length) return;
    const first = blocks[0];
    const locked = name => blocks.some(attrs => attrs.settingLocks & settingLocks[name]);
    const shared = read => blocks.every(attrs => read(attrs) === read(first)) ? read(first) : mixedValue;
    for (const [name, input] of paragraphFields) {
        const values = shared(attrs => attrs.settings?.[name] ?? null);
        const inherited = shared(({ layout }) => (layout?.paragraph?.inherited ?? layout?.paragraph)?.[paragraphMeasures[name]]);
        input.disabled = locked(name);
        input.value = typeof values === 'number' ? values / 20 : '';
        input.dataset.stylePlaceholder = Number.isFinite(inherited) ? `${inherited} pt from style` : 'Use style';
        input.placeholder = input.disabled ? 'Imported setting' : values === mixedValue ? 'Mixed'
            : input.dataset.stylePlaceholder;
        bounds(input, name);
    }
    const mixedLine = blocks.some(attrs => !sameSpacing(attrs, first));
    paragraphLineRule.disabled = locked('line');
    paragraphLineRule.value = paragraphLineRule.disabled || mixedLine ? 'mixed'
        : first.lineRule ?? (first.lineSpacing == null ? 'style' : 'multiple');
    paragraphLineRule.options[0].text = paragraphLineRule.disabled ? 'Imported setting' : 'Mixed';
    const lineValue = first.lineTwips == null ? first.lineSpacing : first.lineTwips / 20;
    paragraphLineValue.value = mixedLine || lineValue == null ? '' : lineValue;
    const pageBreak = shared(attrs => attrs.settings?.pageBreakBefore ?? null);
    paragraphPageBreak.disabled = locked('pageBreakBefore');
    paragraphPageBreak.value = paragraphPageBreak.disabled || pageBreak === mixedValue ? 'mixed'
        : pageBreak == null ? 'style' : String(pageBreak);
    paragraphPageBreak.options[0].text = paragraphPageBreak.disabled ? 'Imported setting' : 'Mixed';
    changedParagraphFields.clear();
    paragraphDialogTarget = { doc: state.doc, selection: state.selection };
    updateParagraphLineField();
    paragraphCancel.textContent = 'Cancel';
    paragraphError.textContent = '';
    window.CellBridgePanel.open(paragraphDialog, anchor, { keepOpen: () => changedParagraphFields.size > 0 });
    updateHistoryButtons();
    window.addEventListener('beforeunload', warnAboutDraft);
    paragraphDialog.querySelector(':is(input, select):enabled:not([hidden] *)')?.focus();
}

function closeParagraphSettings() {
    const redirected = window.CellBridgePanel.redirected(paragraphDialog);
    paragraphDialogTarget = null;
    paragraphDialog.close();
    updateHistoryButtons();
    if (!drafts.review && !editing.reviewing && !drafts.object && !drafts.comment) window.removeEventListener('beforeunload', warnAboutDraft);
    if (!redirected) view.focus();
}

export function confirmParagraphDiscard() {
    paragraphError.textContent ||= 'Choose Discard changes to close this draft.';
    paragraphCancel.focus();
}

export function bindParagraphSettings() {
    for (const [name, input] of ribbonFields) bindRibbonField(input, name);
    paragraphSettings.addEventListener('click', () => openParagraphSettings());
    ribbonSettings.addEventListener('click', () => openParagraphSettings(ribbonSettings));
    paragraphCancel.addEventListener('click', closeParagraphSettings);
    paragraphDialog.addEventListener('cancel', event => {
        event.preventDefault();
        if (changedParagraphFields.size) confirmParagraphDiscard();
        else closeParagraphSettings();
    });
    for (const event of ['input', 'change']) {
        paragraphForm.addEventListener(event, ({ target }) => {
            changedParagraphFields.add(target);
            paragraphCancel.textContent = 'Discard changes';
            if (target.dataset.stylePlaceholder) target.placeholder = target.dataset.stylePlaceholder;
            if (target === paragraphLineRule) updateParagraphLineField();
        });
    }
    byId('paragraph-reset').addEventListener('click', () => {
        paragraphCancel.textContent = 'Discard changes';
        for (const input of paragraphFields.values()) {
            if (input.disabled) continue;
            input.value = '';
            input.placeholder = input.dataset.stylePlaceholder;
            changedParagraphFields.add(input);
        }
        for (const select of [paragraphLineRule, paragraphPageBreak]) {
            if (select.disabled) continue;
            select.value = 'style';
            changedParagraphFields.add(select);
        }
        updateParagraphLineField();
    });
    paragraphForm.addEventListener('submit', event => {
        event.preventDefault();
        if (!paragraphDialog.open || !paragraphForm.reportValidity()) return;
        const { state } = view;
        if (!editing.canEdit || writeBlocked() || view.composing || state.doc !== paragraphDialogTarget?.doc ||
            !state.selection.eq(paragraphDialogTarget.selection)) {
            paragraphError.textContent = 'The selection or document changed. Reopen paragraph settings for the current selection.';
            return;
        }
        const changed = input => !input.disabled && changedParagraphFields.has(input);
        const settings = {};
        for (const [name, input] of paragraphFields) {
            if (changed(input)) settings[name] = units(input, 20);
        }
        if (changed(paragraphPageBreak)) {
            settings.pageBreakBefore = paragraphPageBreak.value === 'style' ? null : paragraphPageBreak.value === 'true';
        }
        let spacing;
        if (changed(paragraphLineRule) || changed(paragraphLineValue)) {
            const rule = paragraphLineRule.value;
            spacing = { lineSpacing: null, lineRule: null, lineTwips: null };
            if (rule === 'multiple') spacing.lineSpacing = units(paragraphLineValue, 240) / 240;
            else if (pointSpacingRules.has(rule)) {
                spacing.lineRule = rule;
                spacing.lineTwips = units(paragraphLineValue, 20);
            }
        }
        closeParagraphSettings();
        editParagraphLayout(attrs => ({ ...attrs, ...spacing, settings: directParagraphSettings({ ...attrs.settings, ...settings }) }));
    });
}
