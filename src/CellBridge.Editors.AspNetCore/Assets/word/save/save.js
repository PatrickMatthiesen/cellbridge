import { drafts, editing, writeBlocked } from '../access.js';
import { linkDialog, paragraphDialog } from '../controls.js';
import { blockText, paragraphText } from '../document/blocks.js';
import { directSpacing, sameParagraphSettings, sameSpacing } from '../document/format.js';
import { referenceRefresh } from '../document/guard.js';
import { schema } from '../document/schema.js';
import { updateFindControls } from '../document/search.js';
import { mapSavedSources, serialize } from '../document/serialization.js';
import { installSources, model } from '../document/sources.js';
import { updateDocumentDetails } from '../outline.js';
import { updateReviewControls } from '../review/controls.js';
import { session, sync, view } from '../session.js';
import { updateToolbar } from '../toolbar/toolbar.js';
import { post, request } from './api.js';
import { dirty } from './changes.js';
import { clearServerHistory } from './history.js';
import { mergeParagraphs, sameMergeAuthority, sameParagraphShape } from './merge.js';
import { showNotice } from './notice.js';
import { installPeerRevision, useRevision } from './revision.js';
import { updateSaveStatus } from './status.js';

// A normal heading save can also change the cached text of a linked contents
// row. Patch only these server-owned leaves, keeping the caret, unsaved typing
// and local undo history. Use the same values in the saved comparison document.
function refreshContentsRows(snapshot, data) {
    const changed = new Map();
    snapshot.forEach((block, _, index) => {
        if (block.attrs.layout?.reference?.kind !== 'entry') return;
        const { runs, source, readOnly } = data.paragraphs[index];
        const reference = data.layout?.blocks[source]?.reference;
        if (!readOnly || reference?.kind !== 'entry' || blockText(block) === runs.map(run => run.text).join('')) return;
        const layout = { ...block.attrs.layout, reference };
        changed.set(block.attrs.key, { ...block.attrs, layout, runs });
    });
    if (!changed.size) return snapshot;
    const tr = referenceRefresh(view.state);
    view.state.doc.forEach((block, pos) => {
        const attrs = changed.get(block.attrs.key);
        if (attrs) tr.setNodeMarkup(pos, null, attrs);
    });
    const same = view.state.doc === snapshot;
    view.updateState(view.state.apply(tr));
    if (same) return view.state.doc;
    return schema.nodes.doc.create(null, snapshot.children.map(block => {
        const attrs = changed.get(block.attrs.key);
        return attrs ? block.type.create(attrs) : block;
    }));
}

function canReconcileSave(snapshot, base) {
    return model.revision === base && view.state.doc === snapshot && editing.allowEditing && editing.mode === 'editing' &&
        base.canWrite !== false && typeof base.mergeScope === 'string' && base.mergeScope.trim() !== '' &&
        !view.composing && !view.dragging && !editing.reviewing && !drafts.review && !drafts.comment && !drafts.object &&
        !linkDialog.open && !paragraphDialog.open;
}

function sameSaveAuthority(base, revision) {
    return sameMergeAuthority(base, revision) && revision.canWrite !== false && revision.presenceScope === base.presenceScope;
}

function documentChanged() {
    return Object.assign(new Error('The document has changed.'), { status: 409 });
}

async function reconcileSave(attempt, snapshot, original, rejected) {
    attempt.checkSavePermission();
    const { revision: base, paragraphs } = original;
    if (!canReconcileSave(snapshot, base)) return null;
    const fresh = await request().finally(() => attempt.checkSavePermission());
    if (!sameSaveAuthority(base, fresh) || fresh.version === '') throw documentChanged();
    // Presence also reports grant changes, and its version hint can be stale.
    if (fresh.version === base.version) return rejected ? null : original;
    if (fresh.version === rejected?.version) return null;

    const eligible = canReconcileSave(snapshot, base);
    const merged = eligible && mergeParagraphs(snapshot, paragraphs, base, fresh, model);
    if (merged) return { paragraphs: merged, revision: fresh };

    if (eligible || rejected) {
        // Compare by paragraph position only when both reads have the same slots.
        if (fresh.paragraphs.length === base.paragraphs.length &&
            fresh.paragraphs.every((paragraph, index) => paragraph.source === base.paragraphs[index].source)) {
            sync.recoveryParagraphs = fresh.paragraphs;
        }
    }
    if (eligible) throw documentChanged();
    return null;
}

function setReconciling(value) {
    sync.reconciling = value;
    updateReviewControls();
}

export async function save(automatic, attempt) {
    // A review command freezes input while the session saves outstanding edits.
    if (!editing.allowEditing || !dirty() || sync.saving || writeBlocked() || (automatic && sync.failure)) return false;
    const snapshot = view.state.doc;
    sync.saving = true;
    sync.failure = null;
    sync.recoveryParagraphs = undefined;
    showNotice();
    updateSaveStatus();
    try {
        const paragraphs = serialize(snapshot, model);
        const base = model.revision;
        const original = { paragraphs, revision: base };
        let submission = original;
        // Drafts held after reconnect use the explicit Save path.
        if (automatic && sync.peerRefreshPending && canReconcileSave(snapshot, base)) {
            submission = await reconcileSave(attempt, snapshot, original);
            if (!submission || !canReconcileSave(snapshot, base)) return false;
        }

        function send() {
            attempt.checkSavePermission();
            // Freeze input only while a merged write can replace the editor state.
            if (submission !== original) setReconciling(true);
            return post(attempt, { paragraphs: submission.paragraphs }, submission.revision);
        }

        const data = await send().catch(async error => {
            if (error.status !== 409) throw error;
            if (sync.reconciling) setReconciling(false);
            try {
                submission = await reconcileSave(attempt, snapshot, original, submission.revision);
                if (submission && canReconcileSave(snapshot, base)) return await send();
            } catch (retryError) {
                if (session.isSaveUnavailable(retryError)) throw retryError;
            }
            throw error;
        });
        if (submission !== original) {
            const { paragraphs: merged, revision } = submission;
            if (!canReconcileSave(snapshot, base) || !sameSaveAuthority(revision, data) ||
                data.paragraphs.length !== merged.length ||
                merged.some((paragraph, index) => !sameParagraphShape(paragraph, data.paragraphs[index]) ||
                    !sameSpacing(directSpacing(paragraph), data.paragraphs[index]) ||
                    !sameParagraphSettings(paragraph.settings, data.paragraphs[index].settings) ||
                    paragraphText(paragraph) !== paragraphText(data.paragraphs[index]))) throw documentChanged();
            installPeerRevision(data);
        } else {
            if (data.historyReset || (model.revision.history && !data.history)) clearServerHistory();
            const mapping = mapSavedSources(snapshot, data.paragraphs);
            if (!mapping || paragraphs.some((paragraph, index) =>
                !sameParagraphSettings(paragraph.settings, data.paragraphs[index].settings))) {
                throw Object.assign(new Error('The saved document layout changed.'), { status: 409 });
            }
            installSources(mapping);
            useRevision(data);
            model.baseline = refreshContentsRows(snapshot, data);
        }
        sync.autosaved = automatic;
        session.setRecoveryNeeded(false);
        updateReviewControls();
        updateDocumentDetails();
        updateToolbar();
        updateFindControls();
        if (dirty()) session.changed();
        return true;
    } catch (error) {
        if (session.isSaveUnavailable(error)) return false;
        const conflict = error.status === 409;
        sync.failure = { conflict };
        if (session.recoveryMessage) sync.uncertainDocument = snapshot;
        session.setRecoveryNeeded(true);
        let message = error.status === 423 ? 'The document is locked. Close any active Word session and try saving again.' : error.message;
        if (conflict) message += ' Copy your edits before reloading.';
        showNotice(session.recoveryMessage ? '' : message, { copy: true });
        return false;
    } finally {
        sync.saving = false;
        const wasReconciling = sync.reconciling;
        sync.reconciling = false;
        if (wasReconciling || writeBlocked()) updateReviewControls();
        else updateSaveStatus();
    }
}
