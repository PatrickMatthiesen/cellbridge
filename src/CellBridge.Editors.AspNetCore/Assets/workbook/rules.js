import { selectionTarget } from './actions.js';
import { gridRange, parseAddress, rangeAddress } from './addresses.js';
import { element, structureApply } from './elements.js';
import { twoValidationBounds } from './entries.js';
import { authoring } from './state.js';
import {
    prefillStructureInput, showFieldError, structureDefaults, structureFieldsChanged
} from './structure-draft.js';

export const ruleFields = element('rule-fields');
export const ruleList = element('rule-list');
export const removeRule = element('remove-rule');
export const resetRule = element('reset-rule');
const ruleInput = name => element('rule-' + name);
const scaleStops = ['minimum', 'midpoint', 'maximum'];

export function prepareRule(rule) {
    authoring.target.rule = rule;
    Object.assign(authoring.target, selectionTarget(rule));
    ruleList.value = String(rule.priority);
    element('structure-selection').textContent = authoring.target.sheet + ' · ' + rule.range;
    const set = (name, value) => prefillStructureInput(ruleInput(name), value);
    function check(name, value) {
        ruleInput(name).checked = Boolean(value);
        set(name, String(Boolean(value)));
    }
    set('range', rule.range);
    set('priority', rule.priority);
    check('stop', rule.stopIfTrue);
    ruleInput('text').parentElement.hidden = ruleInput('text').disabled = rule.text == null;
    ruleInput('comparison').hidden = ruleInput('comparison').disabled = !rule.comparison;
    ruleInput('style').hidden = ruleInput('style').disabled = Boolean(rule.dataBar || rule.colorScale);
    ruleInput('scale').hidden = ruleInput('scale').disabled = !rule.colorScale;
    ruleInput('bar').hidden = ruleInput('bar').disabled = !rule.dataBar;
    if (rule.dataBar) {
        set('bar-color', rule.dataBar.color);
        set('min-length', rule.dataBar.minLength);
        set('max-length', rule.dataBar.maxLength);
    } else if (rule.colorScale) {
        for (const name of scaleStops) {
            const stop = rule.colorScale[name];
            set(name, stop?.kind ?? '');
            set(name + '-value', stop?.value ?? (name === 'midpoint' ? 50 : ''));
            set(name + '-color', stop?.color ?? '#FFEB84');
        }
    } else {
        if (rule.comparison) {
            set('operator', rule.comparison.operator);
            set('first', rule.comparison.first);
            set('second', rule.comparison.second ?? '');
        } else set('text', rule.text);
        check('bold', rule.bold);
        check('italic', rule.italic);
        check('use-fill', rule.fill);
        check('use-color', rule.color);
        set('fill', rule.fill ?? '#C6EFCE');
        set('color', rule.color ?? '#000000');
    }
}

export function ruleChanges() {
    const original = authoring.target.rule;
    const rule = { id: original.priority };
    const number = name => ruleInput(name).valueAsNumber;
    const color = name => ruleInput(name).value.toUpperCase();
    const invalid = (name, error) => ({ field: ruleInput(name), error });
    const cells = ruleInput('range').value.split(':').map(parseAddress);
    const [start, end = start] = cells;
    if (cells.length > 2 || !start || !end || start.row > end.row || start.column > end.column)
        return invalid('range', 'Enter one cell or rectangle in ' + gridRange + ', such as A2:B10.');
    const range = rangeAddress(start, end);
    const priority = number('priority');
    if (!Number.isInteger(priority) || priority < 1 || priority >= 2147483647)
        return invalid('priority', 'Enter a whole number from 1 to 2147483646.');
    if (priority !== original.priority) rule.priority = priority;
    if (ruleInput('stop').checked !== original.stopIfTrue) rule.stopIfTrue = ruleInput('stop').checked;
    if (original.dataBar) {
        const minLength = number('min-length');
        const maxLength = number('max-length');
        if (!Number.isInteger(minLength) || minLength < 0 || minLength > 100)
            return invalid('min-length', 'Enter a whole percentage from 0 to 100.');
        if (!Number.isInteger(maxLength) || maxLength < minLength || maxLength > 100)
            return invalid('max-length', 'Enter a whole percentage from ' + minLength + ' to 100.');
        const bar = original.dataBar;
        if (minLength !== bar.minLength || maxLength !== bar.maxLength || color('bar-color') !== bar.color.toUpperCase())
            rule.dataBar = { minLength, maxLength, color: color('bar-color') };
    } else if (original.colorScale) {
        const scale = {};
        let changed = false;
        for (const name of scaleStops) {
            const kind = ruleInput(name).value;
            const stop = original.colorScale[name];
            if (!kind) {
                changed ||= Boolean(stop);
                continue;
            }
            const item = scale[name] = { kind, color: color(name + '-color') };
            if (kind === 'num' || kind === 'percentile') {
                item.value = number(name + '-value');
                if (!Number.isFinite(item.value)) return invalid(name + '-value', 'Enter a numeric ' + name + '.');
                if (kind === 'percentile' && (item.value < 0 || item.value > 100))
                    return invalid(name + '-value', 'Enter a percentile from 0 to 100.');
            }
            changed ||= !stop || kind !== stop.kind || item.color !== stop.color.toUpperCase() || item.value !== stop.value;
        }
        if (changed) rule.colorScale = scale;
    } else {
        if (original.comparison) {
            const operator = ruleInput('operator').value;
            const first = number('first');
            if (!Number.isFinite(first)) return invalid('first', 'Enter a numeric value.');
            const second = twoValidationBounds(operator) ? number('second') : undefined;
            if (second !== undefined && !Number.isFinite(second)) return invalid('second', 'Enter a numeric maximum.');
            const test = original.comparison;
            if (operator !== test.operator || first !== test.first || second !== test.second)
                rule.comparison = { operator, first, second };
        } else {
            const text = ruleInput('text').value;
            if (text !== structureDefaults.get(ruleInput('text'))) {
                if (!text.trim()) return invalid('text', 'Enter text to compare.');
                if (text.replaceAll('"', '""').length > 510) return invalid('text', 'Enter a shorter text comparison.');
                rule.text = text;
            }
        }
        for (const name of ['bold', 'italic']) {
            if (ruleInput(name).checked !== Boolean(original[name])) rule[name] = ruleInput(name).checked;
        }
        for (const name of ['color', 'fill']) {
            const value = ruleInput('use-' + name).checked ? color(name) : '';
            if (value !== (original[name] ?? '').toUpperCase()) rule[name] = value;
        }
    }
    return { range, rule, changed: range !== original.range || Object.keys(rule).length > 1 };
}

export function configureRule() {
    const { rule } = authoring.target;
    for (const input of ruleFields.querySelectorAll('input[type="checkbox"]')) input.value = String(input.checked);
    if (rule.comparison) {
        const both = twoValidationBounds(ruleInput('operator').value);
        ruleInput('first-label').textContent = both ? 'Minimum' : 'Value';
        ruleInput('second').parentElement.hidden = ruleInput('second').disabled = !both;
    }
    if (rule.colorScale) {
        for (const name of scaleStops) {
            const kind = ruleInput(name).value;
            const input = ruleInput(name + '-value');
            input.parentElement.hidden = input.disabled = kind !== 'num' && kind !== 'percentile';
            ruleInput(name + '-color').parentElement.hidden = !kind;
        }
    }
    const { field, error, changed } = ruleChanges();
    for (const input of ruleFields.querySelectorAll('[aria-invalid]')) input.removeAttribute('aria-invalid');
    showFieldError(field ?? ruleInput('range'), error, ruleInput('error'));
    const draft = structureFieldsChanged();
    ruleList.disabled = removeRule.disabled = structureApply.disabled || draft;
    resetRule.disabled = structureApply.disabled || !draft;
    structureApply.disabled ||= Boolean(error) || !changed;
    structureApply.textContent = 'Save rule';
}

function chooseRule() {
    if (ruleList.disabled) return;
    const rule = authoring.target.rules.find(rule => rule.priority === Number(ruleList.value));
    if (rule && rule !== authoring.target.rule) prepareRule(rule);
}

export function bindRules() {
    ruleList.addEventListener('input', chooseRule);
    ruleList.addEventListener('change', chooseRule);
    ruleFields.addEventListener('input', ({ target }) => {
        if (target === ruleInput('color') || target === ruleInput('fill')) ruleInput('use-' + target.name).checked = true;
    });
}
