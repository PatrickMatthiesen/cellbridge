import { contentsIndent } from '../../word-layout.js';
import { drafts, editing, objectEditsAvailable, reviewNavigationBusy } from '../access.js';
import { authoring, byId, captionEdit, objects, paragraphDialog, references } from '../controls.js';
import { referenceTitles } from '../document/preview.js';
import { previewTextOffset } from '../document/selection.js';
import { model, reviewBlock } from '../document/sources.js';
import { updateReviewControls } from '../review/controls.js';
import { post } from '../save/api.js';
import { dirty } from '../save/changes.js';
import { clearServerHistory, recordServerChange } from '../save/history.js';
import { showNotice } from '../save/notice.js';
import { installServerRevision } from '../save/revision.js';
import { session, sync, view } from '../session.js';
import { clearTableCell } from '../tables/selection.js';
import { flushObjectChanges } from './anchor.js';
import {
    browserHeadingPages, contentsLabel, contentsPage, maxContentsRows, referenceCommand, referenceContext,
    referenceValues, validReferenceText,
} from './contents-model.js';
import { openObjectPanel, updateObjectControls } from './controls.js';
import { closeObjectEdit, submitObjectEdit } from './editor.js';
import { objectChanged } from './values.js';

function headingOptions(select, omit = new Set()) {
    select.replaceChildren();
    for (const [key, text] of drafts.object.targets) {
        if (!omit.has(key)) select.add(new Option(text, key));
    }
}

function renderContents(entries) {
    const { targets, insert } = drafts.object;
    const template = byId('word-contents-row').content.firstElementChild;
    const rows = entries.map(({ target, text, page }, index) => {
        const row = template.cloneNode(true);
        row.dataset.target = target;
        const [label, number] = row.querySelectorAll('input');
        label.value = text;
        number.value = page ?? '';
        number.placeholder = String(contentsPage(target));
        label.title = 'Links to ' + targets.get(target);
        label.setAttribute('aria-label', 'Entry ' + (index + 1));
        number.setAttribute('aria-label', 'Page for entry ' + (index + 1));
        for (const button of row.querySelectorAll('button')) {
            button.setAttribute('aria-label', button.title + ' · ' + (index + 1));
            button.disabled = button.dataset.move === 'up' && index === 0 ||
                button.dataset.move === 'down' && index === entries.length - 1;
        }
        return row;
    });
    references.rows.replaceChildren(...rows);
    headingOptions(references.heading, new Set(entries.map(entry => entry.target)));
    byId('word-contents-add').hidden = !references.heading.length;
    references.summary.textContent = !targets.size ? 'Apply a heading style such as Heading 1 to add an entry.'
        : !rows.length ? insert ? 'Choose a heading to get started.' : 'This will remove the table of contents.'
        : rows.length === 1 ? '1 linked entry' : rows.length + ' linked entries';
    if (targets.size > maxContentsRows && rows.length === maxContentsRows) {
        references.summary.textContent += '. Remove an entry to choose a different heading.';
    }
    references.append.disabled = rows.length >= maxContentsRows;
    references.refresh.disabled = !targets.size;
    references.pages.disabled = !rows.length;
}

function updatedContents(entries, pagesOnly = false, context = drafts.object, keepLabels = false) {
    const { targets, headings } = context;
    const previous = new Map(entries.map(row => [row.target, row]));
    const rows = pagesOnly ? entries : [...headings].slice(0, maxContentsRows).map(([target, heading]) => {
        const old = previous.get(target) ?? context.entries.find(row => row.target === target);
        const text = keepLabels && old ? old.text : contentsLabel(old?.text, heading);
        const row = { target, text, page: old?.page };
        // A full update follows promotions and demotions. Leave custom indents
        // and rows edited only for their labels or page numbers alone.
        if (keepLabels && old) {
            const paragraph = model.revision.layout?.blocks[model.sourceByKey.get(old.key)]?.paragraph;
            const left = paragraph?.left ?? 0;
            if (/^(?:ContentsRow|CellBridgeContentsRow\d*)$/.test(paragraph?.styleId) &&
                left >= 0 && left <= 72 && left % 12 === 0 && left !== contentsIndent(context.levels.get(target)))
                row.refreshLevel = true;
        }
        return row;
    });
    const pages = browserHeadingPages(targets, context.entries, rows);
    return rows.map(row => ({ ...row, page: pages.get(row.target) ?? row.page }));
}

function openCaption(pending, event) {
    const { trigger, reference } = pending;
    const { editor, prefix, number, text, error } = captionEdit;
    // Resolve the click against the formatted preview before replacing its runs.
    let offset;
    if (event?.detail) {
        const { clientX: x, clientY: y } = event;
        const caret = document.caretPositionFromPoint?.(x, y) ?? document.caretRangeFromPoint?.(x, y);
        const node = caret?.offsetNode ?? caret?.startContainer;
        if (node && trigger.contains(node)) offset = previewTextOffset(trigger, node, caret.offset ?? caret.startOffset);
    }
    prefix.value = reference.prefix ?? '';
    number.textContent = reference.number;
    text.value = reference.text;
    error.textContent = '';
    pending.initial = referenceValues();
    pending.preview = [...trigger.childNodes];
    trigger.replaceChildren(editor);
    editor.hidden = false;
    updateReviewControls();
    const before = offset != null && offset <= prefix.value.length;
    const field = before ? prefix : text;
    field.focus({ preventScroll: true });
    if (offset != null) {
        const position = before ? offset : Math.max(0, offset - prefix.value.length - number.textContent.length);
        field.setSelectionRange(position, position);
    } else if (!event || event.type === 'keydown') field.select();
}

export function openReference(trigger, node, action = node?.attrs.layout.reference.kind ?? 'contents', event) {
    if (!editing.canEdit || !objectEditsAvailable() || drafts.object || paragraphDialog.open || view.composing ||
        node && !view.dom.contains(trigger)) return;
    const key = node?.attrs.key;
    const context = referenceContext(key, action);
    if (!context) {
        showNotice('This reference has changed or its heading is unavailable. Reopen the document to check it.');
        return;
    }
    const { reference, entries } = context;
    const manager = action === 'contents';
    const insert = manager && !entries.length;
    drafts.object = { kind: 'reference', action, trigger, key, insert, ...context };
    if (action === 'caption') return openCaption(drafts.object, event);
    objects.pictureFields.hidden = authoring.tableFields.hidden = authoring.palette.hidden = authoring.uploadFields.hidden = true;
    objects.title.textContent = manager ? insert ? 'Insert table of contents' : 'Table of contents' : referenceTitles[action];
    objects.error.textContent = objects.status.textContent = '';
    objects.dialog.setAttribute('aria-describedby', 'word-reference-help');
    references.fields.hidden = false;
    references.manager.hidden = !manager;
    references.label.hidden = manager;
    references.entry.hidden = action !== 'entry';
    if (manager) {
        references.options.setAttribute('aria-expanded', 'true');
        const linked = entries.filter(row => context.targets.has(row.target));
        renderContents(insert ? updatedContents([]) : linked);
        references.help.textContent = insert
            ? 'Insert links at the start of the document. Page numbers are estimated at paper size.'
            : linked.length < entries.length
                ? 'Entries whose headings are now empty or body text will be removed when you apply.'
                : 'Refresh uses heading order. Update pages keeps your labels and order. Page numbers are estimated at paper size.';
    } else {
        references.text.value = reference.text;
        headingOptions(references.target);
        references.target.value = reference.target;
        references.page.value = reference.page;
        references.help.textContent = 'Changing the link keeps your label and page until you update them.';
    }
    drafts.object.initial = referenceValues();
    updateReviewControls();
    updateObjectControls();
    openObjectPanel(trigger, node ? 'right' : 'bottom');
    (manager ? references.rows.querySelector('input') ?? objects.cancel : references.text).focus();
}

async function updateContentsFromHeadings() {
    if (references.button.disabled || !editing.canEdit || reviewNavigationBusy() || view.composing || paragraphDialog.open) return;
    editing.reviewing = true;
    updateReviewControls();
    try {
        await flushObjectChanges();
        const context = referenceContext(undefined, 'contents');
        if (!context || dirty() || !objectEditsAvailable()) {
            showNotice('The headings or contents links changed. Check the document before updating the contents.');
            return;
        }
        if (!context.headings.size) {
            showNotice('Apply a heading style to the text you want in the table of contents.');
            return;
        }
        if (context.headings.size > maxContentsRows) {
            showNotice('Use Table of contents options to choose up to 256 headings.');
            return;
        }
        const entries = updatedContents(context.entries, false, context, true);
        const insert = !context.entries.length;
        if (entries.length === context.entries.length && entries.every((row, i) => {
            const old = context.entries[i];
            return !row.refreshLevel && old.target === row.target && old.page === row.page && old.text === row.text;
        })) {
            objects.status.textContent = 'Table of contents is up to date.';
            return;
        }
        const referenceEdit = referenceCommand({ ...context, action: 'contents', insert }, { entries });
        const data = await post(session, { referenceEdit });
        recordServerChange(data);
        installServerRevision(data);
        clearTableCell();
        if (insert) view.dom.querySelector('.word-contents-link')?.scrollIntoView?.({ block: 'center' });
        objects.status.textContent = insert ? 'Table of contents inserted.' : 'Table of contents updated.';
    } catch (error) {
        if (error.status === 409) {
            sync.failure = { conflict: true };
            clearServerHistory();
        }
        showNotice(session.recoveryMessage ? '' : error.message, { copy: dirty() });
    } finally {
        editing.reviewing = false;
        updateReviewControls();
    }
}

export function bindContents() {
    captionEdit.editor.addEventListener('input', event => {
        const pending = drafts.object;
        if (pending?.action !== 'caption' || pending.saving) return;
        if (pending.saveFailed || event.target.hasAttribute('aria-invalid') && validReferenceText(event.target.value)) {
            event.target.removeAttribute('aria-invalid');
            captionEdit.error.textContent = '';
            pending.saveFailed = false;
        }
        updateObjectControls();
    });
    captionEdit.editor.addEventListener('keydown', event => {
        if (event.isComposing) return;
        if (event.key === 'Tab') {
            const { prefix, text } = captionEdit;
            if (event.target !== (event.shiftKey ? text : prefix)) return;
            event.preventDefault();
            (event.shiftKey ? prefix : text).focus();
            return;
        }
        if (event.key !== 'Escape' && event.key !== 'Enter' &&
            !((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's')) return;
        event.preventDefault();
        if (drafts.object.saving) return;
        if (event.key === 'Escape' || !objectChanged()) closeObjectEdit();
        else void submitObjectEdit();
    });
    captionEdit.editor.addEventListener('focusout', event => {
        if (drafts.object?.action !== 'caption' || drafts.object.saving || drafts.object.saveFailed ||
            captionEdit.editor.contains(event.relatedTarget)) return;
        if (!objectChanged()) closeObjectEdit(undefined, { focus: false });
        else void submitObjectEdit({ blur: true });
    });
    references.options.addEventListener('click', () => openReference(references.options));
    references.button.addEventListener('click', () => updateContentsFromHeadings());
    references.manage.addEventListener('click', () => {
        if (drafts.object?.action !== 'entry' || objectChanged() || drafts.object.saving) return;
        const { trigger, key } = drafts.object;
        const node = reviewBlock(key)?.block;
        if (!node) return;
        closeObjectEdit(key, { focus: false });
        openReference(trigger, node, 'contents');
    });
    references.sync.addEventListener('click', () => {
        const key = Number(references.target.value);
        const { targets } = drafts.object;
        references.text.value = contentsLabel(references.text.value, targets.get(key));
        const page = browserHeadingPages(targets).get(key);
        if (page) references.page.value = page;
        objects.error.textContent = '';
        updateObjectControls();
    });
    references.manager.addEventListener('click', event => {
        const button = event.target.closest('button');
        if (!button || button.matches(':disabled') || drafts.object?.action !== 'contents') return;
        const { entries } = referenceValues();
        const move = button.dataset.move;
        let index;
        if (move) {
            index = Array.from(references.rows.children).indexOf(button.closest('li'));
            const [row] = entries.splice(index, 1);
            if (move !== 'remove') {
                index += move === 'up' ? -1 : 1;
                entries.splice(index, 0, row);
            }
            renderContents(entries);
        } else if (button === references.append) {
            const target = Number(references.heading.value);
            index = entries.length;
            const old = drafts.object.entries.find(row => row.target === target);
            entries.push({ target, text: old?.text ?? drafts.object.targets.get(target),
                page: old?.page ?? browserHeadingPages(drafts.object.targets).get(target) });
            renderContents(entries);
        } else {
            const pagesOnly = button === references.pages;
            const updated = updatedContents(entries, pagesOnly);
            const unchanged = JSON.stringify(updated) === JSON.stringify(entries);
            renderContents(updated);
            references.summary.textContent += unchanged ? '. No changes found.'
                : pagesOnly ? '. Page numbers updated.' : '. Refreshed from headings.';
            if (button === references.refresh && !button.matches(':focus')) button.focus();
        }
        objects.error.textContent = '';
        updateObjectControls();
        if (index == null) return;
        const row = references.rows.children[Math.min(index, entries.length - 1)];
        const next = row?.querySelector(`[data-move="${move}"]:enabled`) ?? row?.querySelector('input') ?? references.heading;
        next.focus();
    });
}
