import { Selection, TextSelection } from '../../word-engine.js';
import { drafts, editing, objectEditsAvailable } from '../access.js';
import { authoring, linkDialog, objects, paragraphDialog } from '../controls.js';
import { nativeFormattingTargetIsProtected } from '../document/selection.js';
import { keyForSource, reviewBlock } from '../document/sources.js';
import { updateReviewControls } from '../review/controls.js';
import { showNotice } from '../save/notice.js';
import { session, sync, view } from '../session.js';
import { clearTableCell } from '../tables/selection.js';
import { insertionAnchor } from './anchor.js';
import { readPictureFile } from './picture-fields.js';
import { saveAuthoring } from './save.js';

let reading = false;
const choosePosition = 'Place the caret in editable body text to insert a picture.';

function available() {
    return editing.canEdit && objectEditsAvailable() && !view.composing && !drafts.object && !drafts.comment &&
        !linkDialog.open && !paragraphDialog.open && !sync.peerRefreshPending && !session.saveBlock && !sync.failure;
}

function blockedTarget(target) {
    return !view.dom.contains(target) || target.closest('[contenteditable="false"], [inert], input, textarea, button');
}

function hasFiles(transfer) {
    return transfer?.types?.includes('Files') || transfer?.files?.length ||
        Array.from(transfer?.items ?? []).some(item => item.kind === 'file');
}

export function bindPictureTransfers() {
    // Capture before ProseMirror. Protected views can stop editor events, and
    // a file dropped outside the text can otherwise navigate away from edits.
    document.addEventListener('dragover', event => {
        if (!event.dataTransfer || event.target === authoring.file) return;
        const files = hasFiles(event.dataTransfer);
        if (!files && !view.dom.contains(event.target)) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = files && !reading && available() && !blockedTarget(event.target) ? 'copy' : 'none';
    }, true);
    document.addEventListener('drop', event => {
        if (event.target === authoring.file || !view.dom.contains(event.target) && !hasFiles(event.dataTransfer)) return;
        event.preventDefault();
        transferPicture(event, event.dataTransfer);
    }, true);
    view.dom.addEventListener('paste', event => {
        const data = event.clipboardData;
        if (!hasFiles(data)) return;
        // A copied spreadsheet range can include a bitmap alongside the table.
        if (/<table\b/i.test(data.getData?.('text/html')) && data.getData('text/plain')?.trim()) return;
        event.preventDefault();
        transferPicture(event, data);
    }, true);
}

function transferPicture(event, transfer) {
    if (sync.failure || session.recoveryMessage) return;
    if (reading || !available()) {
        showNotice(session.saveBlock || 'Insert pictures in Editing mode after finishing the current edit.');
        return;
    }
    const files = transfer?.files?.length ? transfer.files :
        Array.from(transfer?.items ?? []).filter(item => item.kind === 'file').map(item => item.getAsFile());
    if (files.length !== 1 || !files[0] || files[0].type && !/^image\/(png|jpeg)$/i.test(files[0].type)) {
        showNotice('Paste or drop one PNG or JPEG file at a time.');
        return;
    }
    if (blockedTarget(event.target)) return showNotice(choosePosition);
    if (event.type === 'drop') {
        const hit = view.posAtCoords({ left: event.clientX, top: event.clientY });
        const { doc } = view.state;
        const cursor = hit && doc.resolve(hit.pos);
        if (!cursor?.parent.isTextblock || hit.inside < 0 ||
            event.target !== view.dom && !view.nodeDOM(cursor.before()).contains(event.target)) return showNotice(choosePosition);
        view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, cursor.pos)));
        view.focus();
    }
    if (!view.state.selection.$cursor || nativeFormattingTargetIsProtected()) return showNotice(choosePosition);
    clearTableCell();
    void insertPicture(files[0]);
}

async function insertPicture(file) {
    const { doc, selection } = view.state;
    const pending = insertionAnchor();
    reading = true;
    objects.status.textContent = 'Loading picture…';
    let pictureInsert;
    try {
        const { data, width, height } = await readPictureFile(file);
        pictureInsert = { data, width, height, alt: '' };
    } catch (error) {
        if (!sync.failure) showNotice(error.message);
        return;
    } finally {
        reading = false;
        objects.status.textContent = '';
    }
    if (!available() || !view.hasFocus() || nativeFormattingTargetIsProtected() ||
        view.state.doc !== doc || !selection.eq(view.state.selection)) {
        if (!sync.failure) showNotice('The insertion point changed. Paste or drop the picture again.');
        return;
    }

    // Freeze input only while flushing text and installing the saved revision.
    editing.reviewing = true;
    updateReviewControls();
    try {
        await saveAuthoring(pending, { pictureInsert });
        objects.status.textContent = 'Picture inserted.';
    } catch (error) {
        if (sync.failure) return; // A failed text save already offers recovery.
        if (error.status === 409) {
            sync.failure = { conflict: true };
            showNotice('The document changed on the server. Reopen the document to continue editing.');
        } else if (error.status === 423) showNotice('The document is locked. Close any active Word session and try again.');
        else showNotice(session.recoveryMessage ? '' : error.message);
        return;
    } finally {
        editing.reviewing = false;
        updateReviewControls();
    }
    if (document.activeElement !== document.body && !view.hasFocus()) return;
    const { source, offset } = pictureInsert;
    const picture = reviewBlock(keyForSource(offset === 0 ? source : source + 1));
    if (picture) {
        const after = view.state.doc.resolve(picture.pos + picture.block.nodeSize);
        view.dispatch(view.state.tr.setSelection(Selection.near(after, after.nodeAfter?.isTextblock ? 1 : -1)).scrollIntoView());
    }
    view.focus();
}
