import { cellWritable, drafts, inlineReference, objectEditsAvailable } from '../access.js';
import { authoring, captionEdit, cellEdit, cellMargins, noteEdit, objects, pageOptions } from '../controls.js';
import { keyForSource, model, reviewBlock } from '../document/sources.js';
import { updateReviewControls } from '../review/controls.js';
import { post } from '../save/api.js';
import { dirty } from '../save/changes.js';
import { recordServerChange } from '../save/history.js';
import { showNotice } from '../save/notice.js';
import { installServerRevision } from '../save/revision.js';
import { session, sync, view } from '../session.js';
import { focusCellEditor } from '../tables/cells.js';
import { directTableAction, tableFieldValue } from '../tables/layout.js';
import { canAppendRow, clearTableCell } from '../tables/selection.js';
import { styleChanges, validateStyleChanges } from '../toolbar/style-fields.js';
import { sameDefinition } from '../toolbar/style-gallery.js';
import { saveStyle } from '../toolbar/styles.js';
import { flushObjectChanges, insertionMoved } from './anchor.js';
import { referenceCommand, validateReference } from './contents-model.js';
import { canRemovePicture, openObjectPanel, updateObjectControls } from './controls.js';
import { noteNames } from './note-model.js';
import { pageOptionLabels, pageSetupAvailable, pageStoryTarget, validatePageSetup } from './page-fields.js';
import { sameObjectLayout } from './target.js';
import { objectChanged, objectValues } from './values.js';

function authoringChange(pending) {
    const { action } = pending;
    if (pending.kind === 'upload') {
        if (!pending.image) return null;
        if (authoring.alt.value.length > 256) {
            objects.error.textContent = 'Alternative text must be 256 characters or fewer.';
            authoring.alt.focus();
            return null;
        }
        const { data, width, height } = pending.image;
        return { pictureInsert: { data, width, height, alt: authoring.alt.value } };
    }
    const tableEdit = {};
    if (!authoring.grid.hidden) {
        if (!authoring.rows.reportValidity() || !authoring.columns.reportValidity()) return null;
        tableEdit.rows = authoring.rows.valueAsNumber;
        tableEdit.columns = authoring.columns.valueAsNumber;
    }
    if (pending.kind === 'insertTable' || action === 'insertNested') {
        if (tableEdit.rows * tableEdit.columns > 4000) {
            objects.error.textContent = 'Choose a table with 4,000 cells or fewer.';
            return null;
        }
        if (pending.kind === 'insertTable') return { tableEdit: { kind: 'insert', ...tableEdit } };
    }
    const { row, column, cell, table } = pending.target;
    Object.assign(tableEdit, { kind: action, row, column });
    if (table.tableIndex) tableEdit.tableIndex = table.tableIndex;
    if (action === 'rowBefore' || action === 'rowAfter') {
        tableEdit.kind = 'insertRow';
        if (action === 'rowAfter') tableEdit.row += cell.rowSpan;
    }
    if (action === 'columnBefore' || action === 'columnAfter') {
        tableEdit.kind = 'insertColumn';
        if (action === 'columnAfter') tableEdit.column += cell.colSpan;
    }
    if (action === 'merge' && tableEdit.rows * tableEdit.columns < 2) {
        objects.error.textContent = 'Choose at least two cells to merge.';
        return null;
    }
    if (!authoring.sizeField.hidden) {
        if (!authoring.size.reportValidity()) return null;
        tableEdit.size = authoring.size.valueAsNumber;
    }
    if (!authoring.colorField.hidden) tableEdit.color = authoring.color.value.toUpperCase();
    if (!authoring.rowSetting.parentElement.hidden) tableEdit.enabled = authoring.rowSetting.checked;
    if (action === 'tableAlign' || action === 'cellVerticalAlign') tableEdit.align = authoring[action].value;
    if (action === 'cellMargins') {
        tableEdit.margins = {};
        for (const [side, input] of Object.entries(cellMargins)) {
            if (!input.reportValidity()) return null;
            if (tableFieldValue(input) !== pending.initialFields.get(input)) tableEdit.margins[side] = input.valueAsNumber;
        }
    }
    return { tableEdit };
}

export async function saveAuthoring(pending, change) {
    await flushObjectChanges();
    const { key, target } = pending;
    const source = model.sourceByKey.get(key);
    const current = reviewBlock(key);
    if (dirty() || !objectEditsAvailable() || (key != null && !current) ||
        (!target && insertionMoved(pending)) ||
        (source == null && model.revision.paragraphs.length && key != null) ||
        (target && (current?.block.attrs.layout !== target.layout || !sameObjectLayout(target.layout, source)))) {
        pending.stale = true;
        throw new Error('The insertion point or table changed. Reopen the document, then try again.');
    }
    if (!objects.dialog.open && pending.action?.startsWith('delete') && !directTableAction(pending.action)) {
        throw new Error('Undo is no longer available. Confirm deletion to continue.');
    }
    const command = change.tableEdit ?? change.pictureInsert;
    command.source = source ?? -1;
    if (pending.offset != null) command.offset = pending.offset;
    const data = await post(session, change);
    recordServerChange(data);
    installServerRevision(data);
    clearTableCell();
    return data;
}

export function createObjectSaver({ closeObjectEdit }) {
    return async function submitObjectEdit(destination) {
        const pending = drafts.object;
        if (!pending || view.composing || pending.rich?.composing || pending.saving ||
            pending.kind === 'text' && !cellWritable(pending)) return;
        const note = pending.action === 'note';
        const removeNote = note && destination?.removeNote === true;
        const removing = destination?.removePicture === true;
        if (removing) {
            if (!pending.confirmRemove || !canRemovePicture(pending) || objects.confirmRemove.disabled || objectChanged()) return;
        } else if (destination?.appendRow) {
            if (!canAppendRow(pending) || objectChanged()) return;
        } else if (inlineReference()) {
            if (pending.stale || !objectEditsAvailable()) return;
            if (removeNote) {
                if (pending.insert || objectChanged()) return;
            } else if (!pending.insert && !objectChanged()) return;
        } else if ((pending.kind === 'text' ? cellEdit.apply : objects.apply).disabled) return;
        const { key, kind, layout, tableParagraph } = pending;
        const feedback = kind === 'text' ? cellEdit.error : note ? noteEdit.error
            : pending.action === 'caption' ? captionEdit.error : objects.error;
        if (pending.authoring && !pending.target && insertionMoved(pending)) {
            feedback.textContent = 'The insertion point changed. Return to the original position or reopen this panel.';
            return;
        }
        const change = removing || removeNote ? { delete: true }
            : pending.authoring ? authoringChange(pending) : objectValues(kind);
        if (!change) return;
        if (kind === 'style' && !validateStyleChanges(pending.initial, change)) return;
        if (kind === 'pageSetup' && !validatePageSetup(change)) return;
        if (kind === 'reference' && !removeNote && !validateReference(pending.action)) return;
        if (kind === 'picture' && !removing) {
            if (change.name === pending.initial.name) delete change.name;
            else if (!/\P{White_Space}/u.test(change.name) || change.name.length > 256 ||
                /[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u.test(change.name)) {
                feedback.textContent = 'Enter a valid picture name of 1 to 256 characters.';
                objects.name.focus();
                return;
            }
            if (change.alignment === pending.initial.alignment) delete change.alignment;
            else if (!['left', 'center', 'right'].includes(change.alignment)) {
                feedback.textContent = 'Choose left, center or right alignment.';
                objects.alignment.focus();
                return;
            }
            // The server can preserve a dimension or description when omitted.
            // This leaves existing sizes below 1 pt available for alt-only edits.
            for (const field of ['width', 'height']) {
                if (change[field] === pending.initial[field]) delete change[field];
                else if (!objects[field].reportValidity()) return;
                else change[field] = objects[field].valueAsNumber;
            }
            if (change.alt.length > 256) {
                objects.error.textContent = 'Alternative text must be 256 characters or fewer.';
                objects.alt.focus();
                return;
            }
            if (change.alt === pending.initial.alt) delete change.alt;
            if (pending.image) change.data = pending.image.data;
        }
        pending.saving = true;
        if (kind !== 'text') updateReviewControls();
        feedback.textContent = '';
        updateObjectControls();
        try {
            if (pending.authoring) {
                const command = change.tableEdit ?? change.pictureInsert;
                const data = await saveAuthoring(pending, change);
                closeObjectEdit();
                objects.status.textContent = kind === 'upload' ? 'Picture inserted.'
                    : kind === 'insertTable' || command.kind === 'insertNested' ? 'Table inserted.' : 'Table layout saved.';
                focusAuthoredBlock(pending, command, data);
                return;
            }
            await flushObjectChanges();
            if (kind === 'style') {
                const { definition, initial } = pending;
                if (dirty() || !objectEditsAvailable() || !sameDefinition(definition)) {
                    pending.stale = true;
                    throw new Error('This style changed or is no longer available. Review your edits before reopening it.');
                }
                const properties = styleChanges(initial, change);
                await saveStyle({ kind: 'updateStyle', id: definition.id, properties });
                closeObjectEdit();
                objects.status.textContent = definition.name + ' style updated.';
                return;
            }
            if (kind === 'reference') {
                const referenceEdit = referenceCommand(pending, change);
                const data = await post(session, { referenceEdit });
                recordServerChange(data);
                installServerRevision(data);
                clearTableCell();
                closeObjectEdit(keyForSource(referenceEdit.source), { focus: !destination?.blur });
                objects.status.textContent = note ? noteNames[pending.reference.kind] + (change.delete ? ' deleted.' : ' saved.')
                    : pending.action === 'contents'
                    ? change.entries.length ? 'Table of contents saved.' : 'Table of contents removed.'
                    : pending.action === 'caption' ? 'Caption saved.' : 'Contents entry saved.';
                return;
            }
            if (kind === 'pageSetup') {
                const { story } = pending;
                const available = pageSetupAvailable();
                const target = story && available && pageStoryTarget(model.revision.layout.page, story.kind, story.index === 0);
                if (dirty() || !objectEditsAvailable() || !available ||
                    story && (target?.field !== story.field || target.scope !== story.scope) ||
                    Object.entries(pending.initial).some(([field, value]) => model.revision.layout.page[field] !== value)) {
                    pending.stale = true;
                    throw new Error('Page setup changed or is no longer available. Review your edits before reopening the document.');
                }
                for (const field of Object.keys(pageOptions)) {
                    if (change[field] === pending.initial[field]) delete change[field];
                }
                const data = await post(session, { pageSetup: change });
                recordServerChange(data);
                installServerRevision(data);
                clearTableCell();
                closeObjectEdit(undefined, { focus: !story || document.activeElement === story.input });
                objects.status.textContent = story ? pageOptionLabels[story.kind + 'Text'] + ' saved.' : 'Page setup saved.';
                return;
            }
            // A text save can renumber source blocks. Resolve the saved source through
            // its editor key, then verify the object layout still matches the draft.
            const source = model.sourceByKey.get(key);
            const current = reviewBlock(key);
            if (dirty() || current?.block.attrs.layout !== layout || !sameObjectLayout(layout, source) ||
                !objectEditsAvailable()) {
                pending.stale = true;
                throw new Error('This object changed. Copy your draft, then reopen the document.');
            }
            if (destination?.appendRow) {
                const row = layout.table.rows.length;
                const data = await post(session, { tableEdit: { kind: 'insertRow', source, row, column: 0 } });
                const first = data.layout?.blocks[source]?.table?.rows[row]?.cells[0]?.paragraphs[0];
                recordServerChange(data);
                installServerRevision(data);
                closeObjectEdit(keyForSource(source), { destination: { tableParagraph: first?.tableParagraph } });
                objects.status.textContent = 'Table row inserted.';
                return;
            }
            const data = await post(session, { objectEdit: { source, tableParagraph, ...change } });
            recordServerChange(data);
            installServerRevision(data);
            closeObjectEdit(keyForSource(source), { destination });
            objects.status.textContent = kind === 'text' ? 'Table text saved.'
                : removing ? 'Picture removed.' : pending.image ? 'Picture replaced.' : 'Picture properties saved.';
        } catch (error) {
            pending.saveFailed = true;
            if (error.status === 409) {
                sync.failure = { conflict: true };
                showNotice('The document changed on the server. Reopen the document to continue editing.', { copy: kind === 'text' });
                feedback.textContent = 'The document changed on the server. Review your local edits before reopening the document.';
            } else {
                const message = error.status === 423 ? 'The document is locked. Close any active Word session and try again.'
                    : session.recoveryMessage || error.message;
                if (session.recoveryMessage) showNotice();
                feedback.textContent = message;
            }
        } finally {
            if (drafts.object === pending) {
                pending.saving = false;
                if (removing) pending.confirmRemove = false;
                // A direct resize has no open panel. Keep its draft available for retry or recovery.
                if (kind === 'picture' && !objects.dialog.open) openObjectPanel(pending.trigger, 'right');
                if (kind !== 'text') updateReviewControls();
                updateObjectControls();
                if (pending.story) {
                    if (!sync.failure && !session.recoveryMessage) showNotice(feedback.textContent);
                    pending.story.input.focus();
                } else if (note) {
                    if (!noteEdit.editor.contains(document.activeElement)) noteEdit.text.focus();
                } else if (pending.action === 'caption') {
                    if (!captionEdit.editor.contains(document.activeElement)) captionEdit.text.focus();
                } else if (kind === 'text') focusCellEditor();
                else if (!objects.dialog.contains(document.activeElement)) objects.cancel.focus();
            }
        }
    };
}

export function focusAuthoredBlock(pending, command, data) {
    if (command.kind === 'deleteTable') return;
    const source = pending.kind === 'layout' || command.offset === 0 ? command.source
        : command.source === -1 ? data.paragraphs.at(-1)?.source : command.source + 1;
    const block = reviewBlock(keyForSource(source));
    const dom = block && view.nodeDOM(block.pos);
    if (!dom) return;
    const original = pending.target;
    const tableIndex = command.tableIndex ?? 0;
    const gridCells = `[data-word-cell][data-table-index="${tableIndex}"]`;
    const cell = original && dom.querySelector(`${gridCells}[data-row="${original.row}"][data-column="${original.column}"]:not([inert] *)`);
    const nestedCell = command.kind === 'insertNested' && cell?.querySelector(':scope > .word-table:last-of-type [data-word-cell]');
    const target = nestedCell || cell || dom.querySelector(`${gridCells}:not([inert] *)`) ||
        dom.querySelector('[data-object-edit]:not([inert] *)') || dom;
    if (target.hasAttribute('tabindex')) target.focus();
}
