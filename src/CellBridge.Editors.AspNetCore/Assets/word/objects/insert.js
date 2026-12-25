import { cellWritable, drafts, editing, writeBlocked } from '../access.js';
import { authoring, cellEdit, objects, paragraphDialog } from '../controls.js';
import { model } from '../document/sources.js';
import { updateReviewControls } from '../review/controls.js';
import { showNotice } from '../save/notice.js';
import { view } from '../session.js';
import { directTableAction, focusTableLayout, unavailableTableActions, updateAuthoringFields } from '../tables/layout.js';
import { selectedTableCell } from '../tables/selection.js';
import { insertionAnchor } from './anchor.js';
import { openObjectPanel, updateObjectControls } from './controls.js';
import { closeObjectEdit, submitDirectAuthoring, submitObjectEdit } from './editor.js';
import { showPicturePicker } from './picture-fields.js';
import { sameObjectLayout } from './target.js';
import { objectChanged } from './values.js';

export function openAuthoring(kind, trigger, action = '', { docked = false } = {}) {
    if (!editing.canEdit || writeBlocked() || drafts.object || paragraphDialog.open || view.composing) return;
    const target = kind === 'layout' ? selectedTableCell : null;
    if (kind === 'layout' && (!target || !view.dom.contains(target.cell) ||
        !sameObjectLayout(target.layout, model.sourceByKey.get(target.key)))) return;
    const anchor = target ? { key: target.key } : insertionAnchor();
    const anchorIndex = view.state.doc.children.findIndex(block => block.attrs.key === anchor.key);
    const unavailableActions = target ? unavailableTableActions(target) : null;
    if (unavailableActions?.[action]) return;
    showAuthoringDialog({ kind, trigger, target, ...anchor, anchorIndex, action, unavailableActions, authoring: true, docked });
}

function showAuthoringDialog(pending) {
    const { kind, target } = pending;
    const upload = kind === 'upload';
    objects.pictureFields.hidden = true;
    authoring.tableFields.hidden = upload;
    showPicturePicker(kind);
    authoring.context.textContent = target
        ? `${target.table.tableIndex ? 'Nested table, row' : 'Row'} ${target.row + 1}, column ${target.column + 1}` : '';
    objects.error.textContent = objects.status.textContent = '';
    drafts.object = pending;
    updateAuthoringFields();
    updateReviewControls();
    updateObjectControls();
    objects.dialog.classList.toggle('word-layout-dialog', kind === 'layout');
    if (upload) {
        authoring.file.click();
        return;
    }
    if (directTableAction(pending.action)) {
        void submitDirectAuthoring(pending);
        return;
    }
    openObjectPanel(target?.cell ?? pending.trigger);
    if (kind === 'layout') {
        focusTableLayout();
    } else if (pending.docked) {
        authoring.rows.focus();
        authoring.rows.select();
    } else {
        const cell = authoring.grid.querySelector('.editor-size-grid [tabindex="0"]');
        if (cell) cell.focus({ preventScroll: true });
        else {
            authoring.rows.focus();
            authoring.rows.select();
        }
    }
}

function setTableAction(action) {
    if (drafts.object?.kind !== 'layout' || drafts.object.saving || drafts.object.stale ||
        writeBlocked() || view.composing || drafts.object.unavailableActions[action]) return;
    const previousAction = drafts.object.action;
    drafts.object.action = action;
    drafts.object.saveFailed = false;
    objects.error.textContent = '';
    updateAuthoringFields();
    updateObjectControls();
    if (directTableAction(action)) {
        void submitDirectAuthoring(drafts.object);
        return;
    }
    objects.dialog.scrollTop = 0;
    focusTableLayout(previousAction);
}

async function openTableLayout(trigger) {
    if (drafts.object?.kind === 'text') {
        const pending = drafts.object;
        const target = selectedTableCell;
        if (!cellWritable(pending) || pending.rich?.composing || pending.cell !== target?.cell) return;
        if (objectChanged()) {
            // The text save replaces the table DOM. Follow the saved paragraph
            // and verify its cell before offering structural changes.
            await submitObjectEdit();
            if (drafts.object === pending) return;
            const current = selectedTableCell;
            if (!current || current === target || drafts.object ||
                current.table.tableIndex !== target.table.tableIndex || current.row !== target.row ||
                current.column !== target.column || current.table.rows.length !== target.table.rows.length ||
                current.table.columns.length !== target.table.columns.length ||
                current.cell.rowSpan !== target.cell.rowSpan || current.cell.colSpan !== target.cell.colSpan) {
                showNotice('Table text saved. Select the cell again to change the table layout.');
                return;
            }
            if (trigger === target.cell) trigger = current.cell;
        } else closeObjectEdit(undefined, { focus: false });
    }
    openAuthoring('layout', trigger);
}

export function bindInsertion() {
    for (const [control, kind] of [[authoring.insertTable, 'insertTable'], [authoring.insertPicture, 'upload']]) {
        control.addEventListener('click', () => openAuthoring(kind, control));
    }
    authoring.cellLayout.addEventListener('click', () => {
        if (authoring.cellLayout.hidden) return;
        openAuthoring('layout', selectedTableCell?.cell);
    });
    authoring.layout.addEventListener('click', () => {
        if (!authoring.layout.disabled) openTableLayout(authoring.layout);
    });
    cellEdit.layout.addEventListener('click', () => {
        if (!cellEdit.layout.hidden && !cellEdit.layout.disabled) openTableLayout(selectedTableCell?.cell);
    });
    authoring.palette.addEventListener('click', event => {
        const button = event.target.closest('button[data-table-action]');
        if (button && !button.disabled) setTableAction(button.dataset.tableAction);
    });
    authoring.back.addEventListener('click', () => setTableAction(''));
}
