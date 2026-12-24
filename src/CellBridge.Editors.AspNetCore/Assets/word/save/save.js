import { drafts, editing, writeBlocked } from '../access.js';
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

function canReconcileSave(snapshot) {
    return view.state.doc === snapshot && !view.composing && !drafts.review && !editing.reviewing && !drafts.object && editing.mode === 'editing';
}

async function reconcileSave(attempt, snapshot, paragraphs) {
    attempt.checkSavePermission();
    const base = model.revision;
    if (typeof base.mergeScope !== 'string' || !base.mergeScope.trim() || !canReconcileSave(snapshot)) return null;
    const fresh = await request().catch(() => null);
    attempt.checkSavePermission();
    if (!sameMergeAuthority(base, fresh) || fresh.version === base.version || fresh.version === '') return null;
    const merged = canReconcileSave(snapshot) && mergeParagraphs(snapshot, paragraphs, base, fresh, model);
    if (!merged) {
        // Compare by paragraph position only when both reads have the same slots.
        if (fresh.paragraphs.length === base.paragraphs.length &&
            fresh.paragraphs.every((paragraph, index) => paragraph.source === base.paragraphs[index].source)) {
            sync.recoveryParagraphs = fresh.paragraphs;
        }
        return null;
    }

    // Freeze input while the retry is in flight so its response can replace
    // the editor state without discarding a newer edit or composition.
    sync.reconciling = true;
    updateReviewControls();
    const saved = await post(attempt, { paragraphs: merged }, fresh);
    if (!canReconcileSave(snapshot) || !sameMergeAuthority(fresh, saved) ||
        saved.paragraphs.length !== merged.length ||
        merged.some((paragraph, index) => !sameParagraphShape(paragraph, saved.paragraphs[index]) ||
            !sameSpacing(directSpacing(paragraph), saved.paragraphs[index]) ||
            !sameParagraphSettings(paragraph.settings, saved.paragraphs[index].settings) ||
            paragraphText(paragraph) !== paragraphText(saved.paragraphs[index]))) return null;
    return saved;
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
        const data = await post(attempt, { paragraphs }).catch(async error => {
            if (error.status !== 409) throw error;
            const reconciled = await reconcileSave(attempt, snapshot, paragraphs).catch(reconcileError => {
                if (session.isSaveUnavailable(reconcileError)) throw reconcileError;
                return null;
            });
            if (!reconciled) throw error;
            return reconciled;
        });
        if (sync.reconciling) installPeerRevision(data);
        else {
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
