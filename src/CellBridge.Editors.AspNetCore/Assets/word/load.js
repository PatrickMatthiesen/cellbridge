import { mountDiscussions } from '../discussions.js';
import { drafts, editing, inlineDraft, writeBlocked } from './access.js';
import { cellEdit, controls, linkDialog, paragraphDialog } from './controls.js';
import { blockText } from './document/blocks.js';
import { updateFindControls } from './document/search.js';
import { keyForSource, model, reviewBlock } from './document/sources.js';
import { mountEditor } from './editor.js';
import { updateObjectRecovery } from './objects/controls.js';
import { bindNotes } from './objects/notes.js';
import { updateDocumentDetails } from './outline.js';
import { wordPresence } from './presence.js';
import { updateReviewControls } from './review/controls.js';
import { showPanel } from './review/panel.js';
import { suggestedBlocks, suggestionLabel } from './review/suggestions.js';
import { request } from './save/api.js';
import { wordDraft } from './save/draft.js';
import { dirty } from './save/changes.js';
import { updateHistoryButtons } from './save/history.js';
import { setStatus, showNotice } from './save/notice.js';
import { installPeerRevision, rebuildSavedBaseline, useRevision } from './save/revision.js';
import { updateSaveStatus } from './save/status.js';
import { session, sync, view } from './session.js';
import { updateAuthoringToolbar } from './tables/selection.js';
import { updateToolbar } from './toolbar/toolbar.js';

let loading = false;

export async function load() {
    if (loading || view) return;
    loading = true;
    setStatus('loading', 'Loading…');
    showNotice();
    controls.loading.hidden = false;
    try {
        const data = await request();
        useRevision(data);
        rebuildSavedBaseline(data.paragraphs);
        controls.workspace.hidden = false;
        if (model.reviewsBySource.size && !window.matchMedia('(max-width: 970px), (max-height: 420px)').matches) showPanel(true);
        updateReviewControls();
        mountEditor(model.baseline);
        bindNotes();
        updateDocumentDetails();
        updateToolbar();
        updateFindControls();
        updateSaveStatus();
        mountDiscussions({
            snapshot: () => model.revision,
            readSelection() {
                if (dirty() || inlineDraft() || drafts.object || sync.saving || editing.reviewing) return null;
                const range = wordPresence.read();
                if (range?.head == null) return null;
                const point = model.baseline.resolve(range.head);
                const paragraph = model.sourceByKey.get(point.parent.attrs.key);
                return Number.isInteger(paragraph) ? { location: { paragraph }, label: wordPresence.describe(range) } : null;
            },
            jumpTo(anchor) {
                const target = reviewBlock(keyForSource(anchor.paragraph), model.baseline);
                return target?.block.isTextblock
                    ? wordPresence.jump({ anchor: target.pos + 1, head: target.pos + 1 })
                    : 'This paragraph is unavailable.';
            },
        });
        if (document.body.dataset.previewRevision) document.dispatchEvent(new Event('editor-version-ready'));
        if (data.presenceScope) {
            session.collaborate({
                presence: wordPresence,
                draft: wordDraft,
                snapshot: () => sync.writeAccessUnconfirmed ? { ...model.revision, canWrite: false } : model.revision,
                busy: () => Boolean(drafts.review || drafts.comment || drafts.object || sync.saving || editing.reviewing || sync.reconciling || writeBlocked() ||
                    view.composing || view.dragging || (editing.canEdit && view.state.storedMarks) ||
                    paragraphDialog.open || linkDialog.open || document.activeElement?.closest('.word-measures') ||
                    controls.tools.querySelector(':is([role="combobox"], #word-style-expand)[aria-expanded="true"]')),
                load: signal => request({ signal }),
                install(data) {
                    sync.writeAccessUnconfirmed = false;
                    sync.peerRefreshPending = false;
                    installPeerRevision(data);
                },
                onPeerChange(pending) {
                    if (sync.peerRefreshPending !== pending) {
                        sync.peerRefreshPending = pending;
                        updateAuthoringToolbar();
                    }
                    updateHistoryButtons();
                    session.resumeAutomatic();
                },
            });
        }
    } catch (error) {
        controls.workspace.hidden = true;
        setStatus('error', 'Could not open');
        showNotice(error.message, { retry: true });
    } finally {
        loading = false;
        controls.loading.hidden = true;
    }
}

export function bindSaveControls() {
    for (const dialog of [linkDialog, paragraphDialog]) dialog.addEventListener('close', session.resumeAutomatic);
    document.addEventListener('editorsaveavailabilitychange', () => {
        if (!view) return;
        updateSaveStatus();
        updateObjectRecovery();
    });
    controls.save.addEventListener('click', () => { view.focus(); void session.flush({ explicit: true }); });
    controls.retry.addEventListener('click', load);
    controls.copy.addEventListener('click', async () => {
        const lines = [];
        const isSuggestion = inlineDraft();
        const tableDraft = drafts.object?.kind === 'text';
        const label = isSuggestion && suggestionLabel();
        if (isSuggestion) lines.push(...suggestedBlocks(view.state.doc).map(block => block.textContent));
        else if (tableDraft) lines.push(drafts.object.rich?.state.doc.textContent ?? cellEdit.input.value);
        else view.state.doc.forEach(block => lines.push(blockText(block)));
        try {
            await navigator.clipboard.writeText(lines.join('\n'));
            const message = isSuggestion ? `Suggested ${label} copied.` : tableDraft ? 'Table draft copied.' : 'Document text copied.';
            showNotice(message + (sync.failure?.conflict ? ' Reload the page to continue editing.' : ''), { copy: true });
        } catch {
            showNotice(tableDraft ? 'Select the table draft and copy it manually.'
                : 'Clipboard access is unavailable. Select the text in the document and copy it manually.', { copy: true });
        }
    });
}
