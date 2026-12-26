import { Selection, TextSelection } from '../../word-engine.js';
import { styleCellEditor } from '../../word-tables.js';
import { drafts, editing, objectEditsAvailable } from '../access.js';
import {
    authoring, byId, captionEdit, cellEdit, cellLabel, controls, editStyle, noteEdit, objects, pageSetup, paragraphDialog,
    references, styleFields,
} from '../controls.js';
import { paragraphText } from '../document/blocks.js';
import { model, reviewBlock } from '../document/sources.js';
import { updateReviewControls } from '../review/controls.js';
import { dirty } from '../save/changes.js';
import { showNotice } from '../save/notice.js';
import { session, sync, view } from '../session.js';
import { focusCellEditor, mountRichCell } from '../tables/cells.js';
import { authoringCell, clearTableCell, selectedTableCell, selectTableCell, tableZoom } from '../tables/selection.js';
import { positionCellActions, resizeCellEditor, updateCellActionHeight } from '../viewport.js';
import { openObjectPanel, updateObjectControls } from './controls.js';
import {
    clearPicturePreview, formatDimension, renderPicturePreview, resizePicture, showPicturePicker,
} from './picture-fields.js';
import { createObjectSaver } from './save.js';
import { objectProjection, sameObjectLayout } from './target.js';
import { objectChanged, objectValues, pictureValues } from './values.js';

export async function submitDirectAuthoring(pending) {
    if (objects.dialog.open) objects.dialog.close();
    await submitObjectEdit();
    if (drafts.object !== pending) return;
    // A failed save or a moved insertion point leaves a draft for retry or recovery.
    openObjectPanel(pending.target?.cell ?? pending.trigger);
    objects.cancel.focus();
}

export const submitObjectEdit = createObjectSaver({ closeObjectEdit });

export function applyCellText() {
    if (drafts.object.saving) return;
    if (objectChanged()) void submitObjectEdit();
    else closeObjectEdit();
}

export function openObjectEdit(node, target, { direction, size, coords } = {}) {
    if (!editing.canEdit || !objectEditsAvailable() || drafts.object || paragraphDialog.open || view.composing) return;
    const { key, layout } = node.attrs;
    const kind = target.dataset.objectEdit;
    const tableParagraph = target.hasAttribute('data-table-paragraph') ? Number(target.dataset.tableParagraph) : undefined;
    const source = model.sourceByKey.get(key);
    if (!sameObjectLayout(layout, source)) {
        showNotice('This object changed. Reopen the document before editing it.');
        return;
    }
    const object = objectProjection(layout, kind, tableParagraph);
    if (!object) return;
    const pending = { key, layout, kind, tableParagraph, trigger: target, anchorIndex: view.state.doc.children.indexOf(node) };
    objects.status.textContent = '';
    if (kind === 'text') {
        pending.cell = target.closest('td, th');
        const cell = authoringCell(target);
        if (cell) selectTableCell(node, cell);
        else clearTableCell();
        pending.cell.classList.add('word-cell-editing');
        cellEdit.error.textContent = '';
        drafts.object = pending;
        if (object.canEditRuns === true) mountRichCell(pending, object, direction, applyCellText);
        else {
            cellEdit.input.value = paragraphText(object);
            pending.initial = objectValues(kind);
            pending.originalHeight = target.getBoundingClientRect().height / tableZoom(target);
            styleCellEditor(cellEdit.input, target);
        }
        // Keep the original text's intrinsic width in the table's column sizing.
        target.setAttribute('data-word-inline-hidden', '');
        target.after(cellEdit.form);
        cellEdit.form.hidden = false;
        // The fixed action bar must also clear the pagination offsets on merged cells.
        if (typeof cellEdit.actions.showPopover === 'function') {
            cellEdit.actions.setAttribute('popover', 'manual');
            cellEdit.actions.showPopover();
        }
        if (!pending.rich) {
            pending.originalWidth = cellEdit.input.clientWidth;
            resizeCellEditor(pending);
        }
        updateReviewControls();
        updateCellActionHeight();
        positionCellActions();
        const { rich } = pending;
        if (rich && coords && document.elementFromPoint) {
            const hit = rich.posAtCoords(coords);
            if (hit) rich.dispatch(rich.state.tr.setSelection(Selection.near(rich.state.doc.resolve(hit.pos))));
        }
        focusCellEditor();
        if (!rich) {
            if (direction) {
                const offset = direction === 'up' ? cellEdit.input.value.length : 0;
                cellEdit.input.setSelectionRange(offset, offset);
            } else cellEdit.input.select();
        }
        (rich?.dom ?? cellEdit.input).scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
        return;
    }
    authoring.tableFields.hidden = true;
    showPicturePicker(kind);
    objects.title.textContent = 'Picture properties';
    objects.pictureFields.hidden = false;
    objects.name.parentElement.hidden = object.canEditName !== true;
    objects.name.value = object.name ?? '';
    objects.alignment.parentElement.hidden = object.canEditAlignment !== true;
    objects.alignment.value = object.alignment ?? object.align ?? 'left';
    objects.width.disabled = objects.height.disabled = false;
    objects.width.value = formatDimension(object.width);
    objects.height.value = formatDimension(object.height);
    objects.lock.checked = true;
    objects.alt.value = object.alt ?? '';
    objects.error.textContent = '';
    drafts.object = {
        ...pending, picture: object, initial: pictureValues(object),
        ratio: object.width / object.height, dimension: objects.width,
    };
    renderPicturePreview(drafts.object);
    if (size) {
        resizePicture(size);
        if (objectChanged()) void submitObjectEdit();
        else closeObjectEdit();
        return;
    }
    updateReviewControls();
    updateObjectControls();
    openObjectPanel(target, 'right');
    const first = object.canEditName === true ? objects.name : objects.width;
    first.focus();
    first.select();
}

export function closeObjectEdit(key = drafts.object.key, { focus = true, destination } = {}) {
    const { story, reference } = drafts.object;
    const { kind, action, preview, tableParagraph, trigger, read, cell, rich, recoveryVisible, authoring: authored } = drafts.object;
    drafts.object = null;
    if (kind === 'upload' || kind === 'picture') {
        read?.abort();
        authoring.file.value = '';
        clearPicturePreview();
    }
    if (action === 'note') {
        noteEdit.editor.hidden = true;
        noteEdit.text.removeAttribute('aria-invalid');
        noteEdit.text.value = '';
        if (preview) trigger.replaceChildren(...preview);
        objects.dialog.before(noteEdit.editor);
    } else if (action === 'caption') {
        captionEdit.editor.hidden = true;
        for (const input of [captionEdit.prefix, captionEdit.text]) {
            input.removeAttribute('aria-invalid');
            input.value = '';
        }
        objects.dialog.before(captionEdit.editor);
        trigger.replaceChildren(...preview);
    } else if (kind === 'text') {
        rich?.destroy();
        cellEdit.input.hidden = false;
        cellEdit.input.setAttribute('aria-label', cellLabel);
        cellEdit.actions.hidePopover?.();
        cellEdit.form.hidden = true;
        cellEdit.form.removeAttribute('style');
        cellEdit.input.removeAttribute('style');
        cell.classList.remove('word-cell-editing');
        trigger.removeAttribute('data-word-inline-hidden');
        objects.dialog.before(cellEdit.form);
        cellEdit.input.value = '';
    } else {
        if (objects.dialog.open) objects.dialog.close();
        if (kind === 'style') {
            styleFields.hidden = styleFields.disabled = true;
            editStyle.setAttribute('aria-expanded', 'false');
            objects.dialog.removeAttribute('aria-describedby');
        }
        if (kind === 'reference') {
            references.fields.hidden = references.fields.disabled = true;
            references.rows.replaceChildren();
            references.options.setAttribute('aria-expanded', 'false');
            objects.dialog.removeAttribute('aria-describedby');
        }
        if (kind === 'pageSetup') {
            if (story) {
                if (story.label) story.input.replaceWith(story.label);
                else story.input.remove();
                pageSetup.storyStatus.textContent = '';
                if (!sync.failure && objects.error.textContent && controls.noticeText.textContent === objects.error.textContent) showNotice();
            }
            pageSetup.fields.hidden = pageSetup.fields.disabled = true;
            pageSetup.button.setAttribute('aria-expanded', 'false');
        }
        if (kind === 'layout') {
            objects.dialog.classList.remove('word-layout-dialog');
            objects.dialog.removeAttribute('aria-describedby');
        }
    }
    if (recoveryVisible) session.setRecoveryNeeded(Boolean(sync.failure && dirty()));
    if (session.recoveryMessage && !dirty() && !sync.uncertainDocument) controls.copy.hidden = true;
    updateReviewControls();
    if (!focus) return;
    if (authored || kind === 'style' || kind === 'pageSetup' || kind === 'reference' && trigger === references.options) {
        // The text caret can precede a selected table. Preserve that table as
        // the insertion point when a dialog or file chooser is canceled.
        if (view.dom.contains(selectedTableCell?.cell)) selectedTableCell.cell.focus({ preventScroll: true });
        else view.focus();
        return;
    }
    const block = reviewBlock(key);
    const dom = block && view.nodeDOM(block.pos);
    if (action === 'note') {
        const row = reference.id != null && dom?.querySelector(
            `.word-footnote[data-word-note="${reference.kind}"][data-note-id="${reference.id}"]`);
        if (row) row.focus({ preventScroll: true });
        else if (dom?.tabIndex >= 0) dom.focus({ preventScroll: true });
        else {
            if (reference.id != null && block?.block.isTextblock) {
                const caret = block.pos + 1 + Math.min(reference.offset, block.block.content.size);
                view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, caret)));
            }
            view.focus();
        }
        return;
    }
    const getTarget = ordinal => dom?.querySelector(`[data-object-edit="${kind}"]${ordinal == null
        ? ':not([data-table-paragraph])' : `[data-table-paragraph="${ordinal}"]`}:not([inert] *)`);
    if (destination?.direction && destination.tableParagraph == null && dom) {
        focusPastTable(block.block, block.pos, dom, destination.direction);
        return;
    }
    const next = destination?.tableParagraph == null ? null : getTarget(destination.tableParagraph);
    const target = kind === 'reference' ? dom?.querySelector('.word-edit-reference') : next ?? getTarget(tableParagraph);
    (target ?? (dom?.tabIndex >= 0 ? dom : view.dom)).focus({ preventScroll: true });
    if (next) openObjectEdit(block.block, next, destination);
}

export const tableTextSelector = '[data-object-edit="text"]:not([inert] *)';
const tableEdgeHint = byId('word-table-edge');

export function tableParagraphs(dom) {
    return [...(dom?.querySelectorAll(tableTextSelector) ?? [])];
}

export function openTableAtEdge(node, dom, direction) {
    const target = tableParagraphs(dom).at(direction === 'up' ? -1 : 0);
    if (!target) return false;
    openObjectEdit(node, target, { direction });
    return drafts.object?.trigger === target;
}

export function focusPastTable(block, pos, dom, direction) {
    const { doc } = view.state;
    const backward = direction === 'up';
    let boundary = backward ? pos : pos + block.nodeSize;
    while (true) {
        const at = doc.resolve(boundary);
        const next = backward ? at.nodeBefore : at.nodeAfter;
        if (!next) break;
        const start = backward ? boundary - next.nodeSize : boundary;
        if (next.isTextblock) {
            const caret = start + 1 + (backward ? next.content.size : 0);
            view.focus();
            view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, caret)).scrollIntoView());
            return;
        }
        if (next.attrs.layout?.table && openTableAtEdge(next, view.nodeDOM(start), direction)) return;
        boundary += backward ? -next.nodeSize : next.nodeSize;
    }
    // At a document edge there may be no textblock to receive a caret.
    // Keep an exit point for focus without inserting a paragraph on an arrow key.
    const edge = tableParagraphs(dom).at(backward ? 0 : -1) ?? dom;
    edge.focus({ preventScroll: true });
    edge.dataset.tableEdge = direction;
    tableEdgeHint.textContent = backward ? 'Enter to write above the table' : 'Enter to write below the table';
    edge.addEventListener('blur', () => {
        delete edge.dataset.tableEdge;
        tableEdgeHint.textContent = '';
    }, { once: true });
}
