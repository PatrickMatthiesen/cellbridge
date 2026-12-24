import { contentsPageNumbers } from '../../word-layout.js';
import { drafts, objectEditsAvailable } from '../access.js';
import { captionEdit, controls, noteEdit, objects, references } from '../controls.js';
import { headingLevel, headingText } from '../document/blocks.js';
import { model } from '../document/sources.js';
import { dirty } from '../save/changes.js';
import { view } from '../session.js';
import { noteCommand, validateNote } from './note-model.js';

export const maxContentsRows = 256;
const maxReferenceText = 2048;

// Source indexes may change when a body edit is saved. Keep editor keys in the
// draft, including for headings which do not have a saved source yet.
export function referenceContext(key, action) {
    const keys = new Map(Array.from(model.sourceByKey, ([key, source]) => [source, key]));
    const targets = new Map();
    const headings = new Map();
    const levels = new Map();
    const groups = [];
    let reference, group;
    view.state.doc.forEach((block, _, index) => {
        const id = block.attrs.key;
        const source = model.sourceByKey.get(id);
        const item = !model.reviewsBySource.has(source) && model.revision.layout?.blocks[source]?.reference;
        if (item?.kind === 'entry') {
            if (!group && index > 0) {
                const title = view.state.doc.child(index - 1);
                if (/^(?:table\s+of\s+)?contents$/i.test(headingText(title))) headings.delete(title.attrs.key);
            }
            group ??= [];
            if (!group.length) groups.push(group);
            const entry = { key: id, text: item.text, target: keys.get(item.target), page: item.page };
            group.push(entry);
            if (id === key) reference = entry;
            return;
        }
        group = null;
        if (id === key && item?.kind === action) reference = item;
        const heading = block.isTextblock && headingText(block);
        const text = heading || (item?.kind === 'heading' && item.text);
        if (text && text.length <= maxReferenceText && !/[\r\n\t]/.test(text)) {
            targets.set(id, text);
            if (heading) {
                headings.set(id, text);
                levels.set(id, headingLevel(block));
            }
        }
    });
    const entries = key == null ? groups[0] ?? [] : groups.find(rows => rows.some(row => row.key === key));
    // A heading can be cleared or changed to body text without losing its bookmark.
    // Refresh must still find the old list so it can remove those entries.
    if (action === 'contents' ? !entries || entries.some(row => row.target == null)
        : !reference || action === 'entry' && !targets.has(reference.target)) return;
    const snapshot = JSON.stringify(action === 'contents' || action === 'entry'
        ? [reference, entries, [...targets], [...levels]] : reference);
    return { reference, entries, targets, headings, levels, snapshot };
}

export function browserHeadingPages(targets, existing = [], proposed) {
    const measured = contentsPageNumbers(view, model.revision.layout?.page, targets, existing, proposed, headingLevel);
    if (measured) return measured;
    const pages = Array.from(controls.editor.querySelectorAll('.word-page-frame'), frame => frame.getBoundingClientRect());
    const result = new Map();
    let index = 0;
    view.state.doc.forEach((block, pos) => {
        if (index >= pages.length || !targets.has(block.attrs.key)) return;
        const bounds = view.nodeDOM(pos)?.getBoundingClientRect();
        if (!bounds?.height) return;
        while (index < pages.length && pages[index].bottom <= bounds.top) index++;
        if (pages[index]?.top <= bounds.top) result.set(block.attrs.key, index + 1);
    });
    return result;
}

export function contentsLabel(label, heading) {
    // Preserve a manually typed section number and its exact spacing.
    const prefix = label?.match(/^\s*\d+(?:\.\d+)*[.)]?\s+/)?.[0] ?? '';
    return heading.startsWith(prefix) ? heading : prefix + heading;
}

export function referenceValues() {
    const { action } = drafts.object;
    if (action === 'note') return { text: noteEdit.text.value };
    if (action === 'caption') return { prefix: captionEdit.prefix.value, text: captionEdit.text.value };
    const text = references.text.value;
    if (action === 'entry') return { target: Number(references.target.value), text, page: references.page.valueAsNumber };
    return { entries: Array.from(references.rows.children, row => {
        const [label, page] = row.querySelectorAll('input');
        return { target: Number(row.dataset.target), text: label.value, page: page.value ? page.valueAsNumber : undefined };
    }) };
}

export function contentsPage(target) {
    // The server retains an existing cache and starts new fields at page one.
    return drafts.object.entries.find(entry => entry.target === target)?.page ?? 1;
}

export function validReferenceText(text) {
    return text.length <= maxReferenceText && !/[\u0000-\u001f\u0085\u2028\u2029]/.test(text);
}

export function validateReference(action) {
    if (action === 'note') return validateNote();
    const inputs = action === 'contents' ? references.rows.querySelectorAll('input')
        : action === 'caption' ? [captionEdit.prefix, captionEdit.text] : [references.text, references.page];
    for (const input of inputs) {
        if (input.type === 'number') {
            if (input.validity.valid && (!input.value || input.valueAsNumber <= 2147483647)) continue;
            objects.error.textContent = 'Enter a whole page number of 1 or more.';
        } else {
            if ((action === 'caption' || input.value.trim()) && validReferenceText(input.value)) continue;
            const message = 'Enter a single line of text with up to 2,048 characters and no tabs.';
            if (action === 'caption') {
                input.setAttribute('aria-invalid', 'true');
                captionEdit.error.textContent = input.getAttribute('aria-label') + ' · ' + message;
            } else objects.error.textContent = message;
        }
        input.focus();
        return false;
    }
    return true;
}

export function referenceCommand(pending, change) {
    if (pending.action === 'note') return noteCommand(pending, change);
    const { action, key, insert, snapshot } = pending;
    const current = referenceContext(key, action);
    const source = insert ? -1 : model.sourceByKey.get(action === 'contents' ? pending.entries[0].key : key);
    const rows = change.entries ?? (action === 'entry' ? [change] : []);
    if (dirty() || !objectEditsAvailable() || current?.snapshot !== snapshot || source == null ||
        rows.some(row => !current.targets.has(row.target) || !model.sourceByKey.has(row.target))) {
        pending.stale = true;
        throw new Error(action === 'caption' ? 'This caption changed or is no longer editable. Copy your draft before reopening the document.'
            : 'The headings or references changed. Review your edits, then reopen this panel.');
    }
    for (const row of rows) row.target = model.sourceByKey.get(row.target);
    const kind = { caption: 'editCaption', entry: 'editEntry', contents: 'setContents' }[action];
    return { kind, source, ...change };
}
