import { cellWritable, drafts, inlineReference, objectEditsAvailable, writeBlocked } from '../access.js';
import {
    authoring, captionEdit, cellEdit, cellMargins, noteEdit, objects, pageSetup, references, styleFields, tableActions,
} from '../controls.js';
import { dirty } from '../save/changes.js';
import { updateHistoryButtons } from '../save/history.js';
import { updateSaveStatus } from '../save/status.js';
import { session, sync } from '../session.js';
import { selectedTableCell } from '../tables/selection.js';
import { updateObjectCommands } from '../toolbar/context.js';
import { updateMarkButtons } from '../toolbar/toolbar.js';
import { reconnectNote } from './note-model.js';
import { objectChanged, objectDraftHasEdits } from './values.js';

export function updateObjectRecovery() {
    const pending = drafts.object;
    if (!pending || pending.kind !== 'text' && !pending.story && !inlineReference() && !objects.dialog.open) return;
    const hasEdits = pending.kind === 'insertTable' || pending.insert || objectChanged();
    const needed = hasEdits && Boolean(pending.saveFailed || session.saveBlock);
    if (!needed && !pending.recoveryVisible) return;
    pending.recoveryVisible = needed;
    const inPanel = pending.kind !== 'text' && !inlineReference();
    session.setRecoveryNeeded(needed || Boolean(sync.failure && dirty()), needed && inPanel ? objects.dialog : undefined);
}

export function canRemovePicture(pending) {
    return pending.kind === 'picture' && pending.tableParagraph == null && pending.picture.canDelete === true;
}

export function updateObjectControls() {
    const { saving, stale, kind, fileSelected, image, read, action, unavailableActions } = drafts.object;
    const changed = objectChanged();
    updateObjectRecovery();
    if (action === 'note') {
        if (!saving) reconnectNote(drafts.object);
        const blocked = Boolean(saving || stale || !objectEditsAvailable());
        noteEdit.text.readOnly = blocked;
        noteEdit.apply.disabled = blocked || !changed;
        noteEdit.cancel.disabled = Boolean(saving);
        noteEdit.remove.disabled = blocked || changed;
        updateSaveStatus();
        return;
    }
    if (action === 'caption') {
        const blocked = Boolean(saving || stale || !objectEditsAvailable());
        for (const input of [captionEdit.prefix, captionEdit.text]) {
            input.readOnly = blocked;
            if (!window.CSS?.supports('field-sizing', 'content')) input.size = Math.max(1, input.value.length);
        }
        updateSaveStatus();
        return;
    }
    if (kind === 'text') {
        const writable = cellWritable(drafts.object);
        cellEdit.input.readOnly = !writable;
        const { rich } = drafts.object;
        if (rich) {
            if (rich.editable !== writable) rich.updateState(rich.state);
            updateMarkButtons(rich.state, rich.editable);
            updateHistoryButtons();
        }
        const applyDisabled = !writable || !changed;
        if (cellEdit.apply.disabled !== applyDisabled) updateObjectCommands();
        cellEdit.apply.disabled = applyDisabled;
        cellEdit.cancel.disabled = Boolean(saving);
        cellEdit.layout.hidden = selectedTableCell?.cell !== drafts.object.cell;
        cellEdit.layout.disabled = !writable;
        cellEdit.progress.textContent = saving ? 'Saving table text…' : '';
        updateSaveStatus();
        return;
    }
    const ready = kind === 'upload' ? Boolean(image)
        : kind === 'layout' ? changed
            : kind === 'insertTable' || changed && (!fileSelected || Boolean(image));
    objects.cancel.textContent = changed ? 'Discard changes' : 'Cancel';
    objects.cancel.disabled = saving;
    const blocked = Boolean(saving || stale || writeBlocked());
    if (kind === 'pageSetup') {
        if (drafts.object.story) drafts.object.story.input.readOnly = blocked || !objectEditsAvailable();
        else pageSetup.fields.disabled = blocked;
    }
    if (kind === 'style') styleFields.disabled = blocked;
    if (changed && drafts.object.confirmRemove) drafts.object.confirmRemove = false;
    const confirming = Boolean(drafts.object.confirmRemove);
    objects.remove.hidden = confirming || !canRemovePicture(drafts.object);
    objects.remove.disabled = blocked || changed;
    objects.question.hidden = objects.confirmRemove.hidden = !confirming;
    objects.confirmRemove.disabled = blocked || !confirming;
    objects.apply.disabled = blocked || !ready || confirming;
    objects.apply.hidden = confirming || kind === 'layout' && !action;
    objects.apply.textContent = kind === 'upload' || kind === 'insertTable' || kind === 'layout' && action === 'insertNested'
        ? 'Insert' : kind === 'layout' && action.startsWith('delete') ? 'Delete' : 'Apply';
    if (kind === 'style') objects.apply.textContent = 'Update style';
    if (kind === 'reference') {
        references.fields.disabled = blocked;
        references.manage.disabled = changed;
        if (action === 'contents') {
            const empty = !references.rows.childElementCount;
            if (drafts.object.insert) {
                objects.apply.textContent = 'Insert';
                objects.apply.disabled = blocked || empty;
            } else if (empty) objects.apply.textContent = 'Remove table';
        }
    }
    if (kind === 'layout') {
        authoring.back.disabled = blocked;
        for (const [command, button] of tableActions) {
            button.disabled = blocked || Boolean(unavailableActions[command]);
            button.title = unavailableActions[command] || '';
        }
        for (const input of [authoring.rowSetting, authoring.tableAlign, authoring.cellVerticalAlign, ...Object.values(cellMargins)])
            input.disabled = blocked;
    }
    for (const input of [authoring.file, authoring.rows, authoring.columns, authoring.size,
        authoring.color, authoring.alt]) input.disabled = Boolean(saving);
    for (const input of [objects.width, objects.height, objects.alt]) input.readOnly = blocked;
    objects.lock.disabled = authoring.resize.disabled = blocked;
    if (kind === 'picture') {
        authoring.file.disabled = blocked;
        objects.name.disabled = blocked || drafts.object.picture.canEditName !== true;
        objects.alignment.disabled = blocked || drafts.object.picture.canEditAlignment !== true;
        authoring.preview.dataset.align = objects.alignment.value;
    }
    authoring.resetPicture.hidden = kind !== 'picture' || !fileSelected;
    authoring.resetPicture.disabled = blocked;
    authoring.resetPicture.textContent = read ? 'Cancel loading picture' : 'Use original picture';
    objects.progress.textContent = saving ? 'Saving changes…' : read ? 'Loading picture…' : '';
    updateSaveStatus();
}

export function openObjectPanel(anchor, side = 'bottom') {
    // Search can open a specific page field or style from another tab.
    const tab = anchor.closest?.('.editor-tab-panel');
    if (tab) {
        if (tab.hidden) window.CellBridgeRibbon?.select(tab.dataset.tab);
        anchor.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
    }
    window.CellBridgePanel.open(objects.dialog, anchor, {
        side, keepOpen: () => Boolean(drafts.object && (drafts.object.saving || objectDraftHasEdits())),
    });
    objects.dialog.scrollTop = 0;
    updateObjectRecovery();
}
