import { renderNote } from './notes-preview.js';
import { mergeNote } from './notes-merge.js';
import { mountDiscussions } from './discussions.js';
import { startDraftRecovery } from './editor-drafts.js';

const api = new URL(document.body.dataset.notesApi, window.location.href);
// The document feed is a sibling of the Notes API within the same route group and PathBase.
const changeFeed = document.body.dataset.notesChangeFeed === 'true'
    ? new URL('../documents/' + api.pathname.split('/').at(-1) + '/changes', api)
    : null;
const element = id => document.getElementById(id);
const workspace = element('note-workspace');
const source = element('note-source');
const textarea = element('note-text');
const preview = element('note-preview');
const previewPane = element('note-preview-pane');
const status = element('note-status');
const syncStatus = element('note-sync-status');
const save = element('note-save');
const recovery = element('note-recovery');
const reopen = element('note-reopen');
const reviewButton = element('note-review');
const comparison = element('note-comparison');
const comparisonStatus = element('note-comparison-status');
const comparisonResults = element('note-comparison-results');
const apply = element('note-apply');
const downloadSaved = element('note-download-saved');
const importButton = element('note-import');
const importFile = element('note-import-file');
const fileStatus = element('note-file-status');
const history = element('note-history');
const historyStatus = element('history-status');
const versions = element('history-versions');
const more = element('history-more');
const restore = element('history-restore');
const historicalPane = element('history-preview-pane');

const encoder = new TextEncoder();
const autosaveDelay = 1000;
const pollInterval = 5000;
const maxPollInterval = 60000;
const newOperation = () => Array.from(crypto.getRandomValues(new Uint8Array(16)),
    byte => byte.toString(16).padStart(2, '0')).join('');
const lineBreaks = /\r\n?/gu;
const isRevision = value => typeof value === 'string' && /^[1-9][0-9]*$/u.test(value);
const normalized = text => text.replace(lineBreaks, '\n');

let note;
let discussions;
let storedDrafts;
let draftAccessChanged = false;
let recoveredDraft = false;
let recoveredBase;
let sourceFocused = false;
let savedText = '';
let lineEnding = '\n';
let saveTimer;
let previewTimer;
let renderedDraft;
let tasksEnabled = false;
let writing = false;
let composing = false;
let activity = 0;
let conflict = false;
let failure = '';
let unavailable = '';
let pendingSave = null;
let pendingRestore = null;
let manualSave = false;
let review = null;
let reviewRequest = 0;
let reviewing = false;
let downloading = false;
let importing = false;
let selectedRevision = null;
let nextOffset;
let listVersion;
let historyRequest = 0;
let historyLoading = false;
let previewRequest = 0;
let cursor = null;
let observedRevision = 0n;
let refreshMetadata = false;
let syncFailed = false;
let pollTimer;
let pollRequest;
let retryDelay = pollInterval;

class RequestError extends Error {
    constructor(response, body) {
        super(body?.error || 'The note request failed. Try again.');
        this.status = response.type === 'opaqueredirect' ? 401 : response.status;
    }
}

function request(path = '', command, signal) {
    if (!command) return readJson(api.href + path, signal);
    return fetchJson(api.href + path, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-CellBridge-CSRF': note.csrfToken },
        body: JSON.stringify(command),
    });
}

function readJson(url, signal) {
    return fetchJson(url, { headers: { Accept: 'application/json' }, cache: 'no-store', signal });
}

async function fetchJson(url, options) {
    const response = await fetch(url, { ...options, mode: 'same-origin', credentials: 'same-origin', redirect: 'manual' });
    const body = await response.json().catch(() => null);
    if (!response.ok || response.type === 'opaqueredirect') throw new RequestError(response, body);
    if (!body) throw new Error('The server did not return a note response. Check your sign-in and try again.');
    return body;
}

function dirty() {
    return Boolean(note && (textarea.value !== savedText || pendingSave !== null));
}

function refreshNeeded() {
    return refreshMetadata || (note !== undefined && observedRevision > BigInt(note.revision));
}

function endingOf(text) {
    const ending = text.match(lineBreaks)?.[0] ?? '\n';
    if (ending === '\r' && text.includes('\n')) return '\n';
    if (ending === '\r\n' && /[\r\n]/u.test(text.replaceAll('\r\n', ''))) return '\n';
    return ending;
}

function localText() {
    return textarea.value.replaceAll('\n', lineEnding);
}

function exceedsLimit(text, ending, maxBytes) {
    return text.length > maxBytes || encoder.encode(text.replaceAll('\n', ending)).length > maxBytes;
}

function oversized() {
    return exceedsLimit(textarea.value, lineEnding, note.maxBytes);
}

function beforeUnload(event) {
    event.preventDefault();
    event.returnValue = '';
}

function canReview() {
    return dirty() && (conflict || refreshNeeded()) && !unavailable && !writing && !composing &&
        !pendingSave && !pendingRestore;
}

function canImport() {
    return note?.canWrite && !unavailable && !writing && !composing && !conflict && !refreshNeeded() &&
        !pendingSave && !pendingRestore;
}

function canToggleTask() {
    return note?.canWrite && !unavailable && !composing && !conflict && !refreshNeeded() && !pendingRestore;
}

function discussionSnapshot() {
    return {
        csrfToken: note?.csrfToken,
        version: !unavailable && !dirty() && !writing && !composing && !conflict && !failure &&
            !pendingRestore && !refreshNeeded() ? note?.discussionVersion : undefined,
    };
}

function readDiscussionSelection() {
    if (!discussionSnapshot().version || source.hidden || !sourceFocused) return;
    const start = textarea.selectionStart;
    const end = textarea.selectionEnd;
    const line = textarea.value.slice(0, start).split('\n').length;
    // A selection ending at the start of the next line does not include that line.
    const endLine = textarea.value.slice(0, end > start ? end - 1 : end).split('\n').length;
    return { location: { line, endLine }, label: line === endLine ? `Line ${line}` : `Lines ${line}–${endLine}` };
}

function lineOffsets(text, { line, endLine }) {
    if (!Number.isSafeInteger(line) || !Number.isSafeInteger(endLine) || line < 1 || endLine < line) return;
    let start = 0;
    let end = 0;
    for (let number = 1; number <= endLine; number++) {
        if (number === line) start = end;
        const next = text.indexOf('\n', end);
        if (number === endLine) return [start, next === -1 ? text.length : next];
        if (next === -1) return;
        end = next + 1;
    }
}

function jumpToDiscussion(anchor) {
    if (discussionSnapshot().version !== anchor.version || source.hidden)
        return 'Open the saved revision to see this location.';
    const offsets = lineOffsets(textarea.value, anchor);
    if (!offsets) return 'This location is unavailable.';
    textarea.focus();
    textarea.setSelectionRange(...offsets);
    return true;
}

function openSavedDiscussionLocation(anchor) {
    if (unavailable || pendingRestore || !isRevision(anchor.revision)) return 'This revision is unavailable.';
    history.open = true;
    if (listVersion === undefined && !historyLoading) void loadHistory();
    void showRevision(anchor.revision, anchor);
    return true;
}

function updateTaskControls() {
    const enabled = Boolean(canToggleTask() && textarea.value === renderedDraft);
    if (enabled === tasksEnabled) return;
    tasksEnabled = enabled;
    for (const checkbox of preview.querySelectorAll('input[data-note-task]')) checkbox.disabled = !enabled;
}

function updateControls() {
    const unsaved = dirty();
    const tooLarge = unsaved && oversized();
    const outdated = refreshNeeded();
    const canWrite = note?.canWrite && !unavailable;
    storedDrafts?.setAccessBlocked(!canWrite || refreshMetadata || draftAccessChanged);
    save.hidden = !canWrite;
    save.disabled = !canWrite || !unsaved || writing || composing || conflict || pendingRestore !== null ||
        (!pendingSave && (tooLarge || outdated));
    save.textContent = failure ? 'Retry save' : 'Save now';
    downloadSaved.hidden = !note || Boolean(unavailable);
    downloadSaved.disabled = downloading;
    importButton.hidden = !canWrite;
    importButton.disabled = importing || !canImport();
    textarea.readOnly = !canWrite || pendingRestore !== null;
    recovery.hidden = !unsaved && !conflict && !outdated && !unavailable;
    element('note-copy').hidden = !unsaved;
    element('note-download').hidden = !unsaved;
    reopen.hidden = !conflict && !outdated && !unavailable;
    reopen.disabled = writing;
    reviewButton.hidden = !canReview();
    reviewButton.disabled = reviewing;
    apply.hidden = review?.text === undefined;
    apply.disabled = reviewing || !canReview();
    updateTaskControls();
    if (unsaved || pendingRestore || composing) window.addEventListener('beforeunload', beforeUnload);
    else window.removeEventListener('beforeunload', beforeUnload);
    restore.hidden = !canWrite || !selectedRevision || selectedRevision.revision === note.revision;
    restore.disabled = unsaved || writing || composing || conflict || (outdated && !pendingRestore);
    restore.textContent = pendingRestore && !writing ? 'Retry restore' : 'Restore this revision';
    more.disabled = pendingRestore !== null || historyLoading;
    element('history-refresh').disabled = pendingRestore !== null;
    discussions?.update();

    if (unavailable) setStatus('unavailable', unsaved
        ? `${unavailable} Copy or download your local edits before reopening.`
        : unavailable);
    else if (!note) setStatus('opening', 'Opening note…');
    else if (conflict) setStatus('conflict', unsaved
        ? 'The note changed. Review saved changes or copy or download your local edits.'
        : 'The note changed. Reopen it before making more changes.');
    else if (writing) setStatus('saving', pendingRestore ? 'Restoring revision…' : 'Saving changes…');
    else if (tooLarge) setStatus('failed', 'Changes are unsaved. Reduce the note to 256 KiB or download your edits.');
    else if (failure) setStatus('failed', unsaved ? `Changes are unsaved. ${failure}` : failure);
    else if (unsaved && manualSave) setStatus('dirty', 'Edits are unsaved. Select Save now to publish them.');
    else if (unsaved) setStatus('dirty', 'Unsaved changes');
    else setStatus('ready', note.canWrite ? 'Saved' : 'Read only');

    let message = '';
    if (!unavailable && outdated && !writing && !conflict) {
        if (pendingSave || pendingRestore)
            message = 'The note is out of date. Retry the pending change to confirm whether it was saved.';
        else if (unsaved || composing)
            message = 'The note is out of date. Review saved changes or copy or download your local edits.';
        else if (failure)
            message = 'The note is out of date. Reopen it to load the saved note.';
        else if (history.open)
            message = 'The note is out of date. Close version history to load the saved note.';
        else
            message = 'The note is out of date. Checking the saved note…';
    }
    if (!unavailable && syncFailed)
        message += (message ? ' ' : '') + 'Could not check for note updates. Retrying…';
    if (syncStatus.textContent !== message) syncStatus.textContent = message;
    syncStatus.hidden = message === '';
}

function setStatus(state, message) {
    status.dataset.state = state;
    if (status.textContent !== message) status.textContent = message;
}

function renderCurrent() {
    renderedDraft = undefined;
    tasksEnabled = false;
    if (!unavailable && !previewPane.hidden) {
        if (note.canWrite && oversized()) {
            preview.textContent = 'Preview is available for notes up to 256 KiB.';
        } else {
            if (note.canWrite) renderedDraft = textarea.value;
            renderNote(preview, renderedDraft ?? note.text, note.format, note.canWrite);
            updateTaskControls();
        }
    }
}

function adoptText(text) {
    note.text = text;
    lineEnding = endingOf(text);
    savedText = normalized(text);
    if (textarea.value !== savedText) {
        textarea.value = savedText;
        sourceFocused = document.activeElement === textarea;
    }
    renderCurrent();
}

function scheduleSave() {
    clearTimeout(saveTimer);
    if (note?.canWrite && dirty() && !writing && !composing && !conflict && !failure && !unavailable &&
        !pendingRestore && !manualSave && !refreshNeeded() && !oversized())
        saveTimer = setTimeout(saveNow, autosaveDelay);
}

function fence(command) {
    return { ...command, operationId: newOperation(), lifecycleGeneration: note.lifecycleGeneration, revision: note.revision };
}

function acceptVersion(version) {
    if (version.lifecycleGeneration !== note.lifecycleGeneration || !isRevision(version.revision) ||
        BigInt(version.revision) < BigInt(note.revision) ||
        (note.discussionVersion && !validDiscussionVersion(version.discussionVersion)))
        throw new Error('The server did not confirm the saved revision. Try again.');
    note.revision = version.revision;
    note.discussionVersion = version.discussionVersion;
}

function writeFailed(error) {
    if ([401, 403, 404].includes(error.status)) draftAccessChanged = true;
    conflict = error.status === 409;
    failure = error instanceof RequestError ? error.message : 'The server did not confirm the change. Try again.';
}

function writeRejected(error, retrying) {
    // A rejection of a retry does not establish the outcome of an earlier request.
    return error.status === 409 || (!retrying && (error.status === 507 ||
        error.status >= 400 && error.status < 500 && error.status !== 408));
}

async function saveNow() {
    clearTimeout(saveTimer);
    if (!note?.canWrite || !dirty() || writing || composing || conflict || unavailable || pendingRestore ||
        (!pendingSave && (refreshNeeded() || oversized()))) return;

    const retrying = pendingSave !== null;
    pendingSave ??= { local: textarea.value, command: fence({ text: localText() }) };
    manualSave = false;
    failure = '';
    ++activity;
    writing = true;
    updateControls();
    try {
        const version = await request('', pendingSave.command);
        if (unavailable) return;
        acceptVersion(version);
        note.text = pendingSave.command.text;
        savedText = pendingSave.local;
        pendingSave = null;
        if (recoveredDraft) {
            recoveredDraft = false;
            void storedDrafts?.confirmStagedSave();
        }
    } catch (error) {
        if (unavailable) return;
        writeFailed(error);
        // Keep the command when the server may have accepted it. A retry uses the same operation ID.
        if (writeRejected(error, retrying)) pendingSave = null;
        return;
    } finally {
        writing = false;
        updateControls();
        scheduleSave();
    }
    storedDrafts?.checkpoint(true);
}

function clearSelection() {
    ++previewRequest;
    selectedRevision = null;
    historicalPane.hidden = true;
    updateControls();
}

async function loadHistory(append = false) {
    if (pendingRestore || unavailable) return;
    ++activity;
    const loadId = ++historyRequest;
    historyLoading = true;
    more.disabled = true;
    if (!append) {
        versions.replaceChildren();
        more.hidden = true;
        clearSelection();
    }
    historyStatus.textContent = 'Loading history…';
    try {
        const page = await request(append ? `/versions?offset=${nextOffset}` : '/versions');
        if (loadId !== historyRequest) return;
        const version = `${page.lifecycleGeneration}:${page.revision}`;
        if (append && listVersion !== version) {
            more.hidden = true;
            historyStatus.textContent = 'History changed. Refresh to see the latest revisions.';
            return;
        }
        listVersion = version;
        for (const item of page.items) {
            const row = document.createElement('li');
            const button = document.createElement('button');
            button.type = 'button';
            button.textContent = `Revision ${item.revision}`;
            button.addEventListener('click', () => showRevision(item.revision));
            const time = new Date(item.modifiedUtc).toLocaleString();
            row.append(button, ` ${time}${item.author ? ` · ${item.author}` : ''}`);
            versions.append(row);
        }
        nextOffset = page.nextOffset;
        more.hidden = nextOffset === null;
        historyStatus.textContent = versions.childElementCount ? '' : 'No saved revisions.';
    } catch (error) {
        if (loadId === historyRequest) historyStatus.textContent = error.message || 'History could not be loaded.';
    } finally {
        if (loadId === historyRequest) {
            historyLoading = false;
            updateControls();
        }
    }
}

async function showRevision(revision, anchor) {
    if (pendingRestore || unavailable) return;
    ++activity;
    clearSelection();
    const loadId = previewRequest;
    historyStatus.textContent = 'Opening saved revision…';
    try {
        const view = await request('/versions/' + encodeURIComponent(revision));
        if (loadId !== previewRequest) return;
        if (view.lifecycleGeneration !== note.lifecycleGeneration) {
            if (changeFeed) refreshMetadata = true;
            else conflict = true;
            updateControls();
            historyStatus.textContent = 'Reopen this note to see its current history.';
            return;
        }
        selectedRevision = view;
        const heading = element('history-heading');
        heading.textContent = `Revision ${view.revision}`;
        heading.tabIndex = -1;
        renderNote(element('history-preview'), view.text, view.format);
        const location = element('history-location');
        location.replaceChildren();
        const text = anchor ? normalized(view.text) : '';
        const offsets = anchor && lineOffsets(text, anchor);
        if (offsets) {
            heading.textContent += ` · ${anchor.label}`;
            location.append(comparisonText(text.slice(...offsets), anchor.label));
        }
        historicalPane.hidden = false;
        historyStatus.textContent = anchor && !offsets ? 'The saved location is unavailable.' : note.canWrite && dirty()
            ? 'Save your edits before restoring a revision.'
            : view.revision === note.revision ? 'This revision is current.' : '';
        updateControls();
        heading.focus();
    } catch (error) {
        if (loadId !== previewRequest) return;
        if (anchor && [401, 403].includes(error.status) && stopAfterReadError(error)) return;
        historyStatus.textContent = error.message || 'The saved revision could not be opened.';
    }
}

async function restoreRevision() {
    const view = selectedRevision;
    if (!view || dirty() || conflict || writing || composing || unavailable || !note.canWrite ||
        view.revision === note.revision || (!pendingRestore && refreshNeeded())) return;
    if (!pendingRestore && !window.confirm(`Restore revision ${view.revision}?`)) return;

    const retrying = pendingRestore !== null;
    pendingRestore ??= fence({});
    ++activity;
    writing = true;
    failure = '';
    updateControls();
    try {
        const version = await request('/versions/' + encodeURIComponent(view.revision) + '/restore', pendingRestore);
        if (unavailable) return;
        acceptVersion(version);
        adoptText(view.text);
        pendingRestore = null;
        historyStatus.textContent = `Restored revision ${view.revision} as revision ${note.revision}.`;
        clearSelection();
    } catch (error) {
        if (unavailable) return;
        writeFailed(error);
        historyStatus.textContent = failure;
        if (writeRejected(error, retrying)) pendingRestore = null;
    } finally {
        writing = false;
        updateControls();
    }
}

function clearReview(message = '') {
    ++reviewRequest;
    reviewing = false;
    review = null;
    comparisonResults.replaceChildren();
    comparisonStatus.textContent = message;
    comparison.hidden = !message;
}

function comparisonText(text, label) {
    const block = document.createElement('pre');
    block.className = 'note-comparison-text';
    block.tabIndex = 0;
    block.setAttribute('aria-label', label);
    block.textContent = text || '(Empty)';
    return block;
}

function showReview(view, headChanged) {
    review = { view };
    comparisonResults.replaceChildren();
    const remote = normalized(view.text);
    const savedDetails = document.createElement('details');
    const summary = document.createElement('summary');
    summary.textContent = `Saved text (revision ${view.revision})`;
    savedDetails.append(summary, comparisonText(remote, 'Saved text'));

    const updatedEnding = endingOf(view.text);
    let message;
    if (!view.canWrite) {
        message = 'You have read access only. Copy or download your local edits to keep them.';
    } else if (view.lifecycleGeneration !== note.lifecycleGeneration || view.format !== note.format) {
        message = 'The saved note was replaced or its format changed. Copy or download your local edits before reopening.';
    } else if (exceedsLimit(textarea.value, updatedEnding, view.maxBytes)) {
        message = 'The draft exceeds 256 KiB. Shorten it or download your local edits.';
    } else {
        const result = mergeNote(recoveredBase?.text ?? savedText, textarea.value, remote);
        if (result.tooComplex) {
            message = 'The changes are too extensive to compare automatically. Review the saved text and keep a copy of your local edits.';
        } else if (result.conflicts) {
            const count = result.conflicts.length;
            message = count === 1 ? 'One group of edits overlaps.' : `${count} groups of edits overlap.`;
            message += ' Compare the original, local and saved text before editing your draft.';
            for (const { start, end, base, local, saved } of result.conflicts.slice(0, 20)) {
                const heading = document.createElement('h3');
                heading.textContent = start === end
                    ? start === 0 ? 'Insertion at the start' : `Insertions after original line ${start}`
                    : start + 1 === end ? `Original line ${end}` : `Original lines ${start + 1}–${end}`;
                const group = document.createElement('div');
                group.className = 'note-conflict';
                for (const [label, text] of [['Original', base], ['Local edits', local], ['Saved edits', saved]]) {
                    const column = document.createElement('div');
                    const title = document.createElement('h4');
                    title.textContent = label;
                    column.append(title, comparisonText(text, `${label}, ${heading.textContent}`));
                    group.append(column);
                }
                comparisonResults.append(heading, group);
            }
            if (count > 20) message += ' The first 20 groups are shown.';
        } else {
            comparisonResults.append(comparisonText(result.text, 'Merged text'));
            if (exceedsLimit(result.text, updatedEnding, view.maxBytes)) {
                message = 'The merged text exceeds 256 KiB. Shorten your draft and review saved changes again.';
            } else {
                review.text = result.text;
                message = 'Review the merged text and apply it to the editor. Use Save now to publish it.';
            }
        }
    }
    comparisonResults.append(savedDetails);
    comparisonStatus.textContent = (headChanged ? 'The saved note changed again. ' : '') + message;
}

async function reviewSavedNote(applying = false) {
    if (!canReview() || reviewing || (applying && review?.text === undefined)) return;
    const previous = review;
    const requestId = ++reviewRequest;
    reviewing = true;
    comparison.hidden = false;
    comparisonStatus.textContent = 'Checking the latest saved note…';
    updateControls();
    element('note-comparison-heading').focus();
    try {
        const view = await request();
        if (requestId !== reviewRequest) return;
        if (!canReview()) {
            clearReview('Review saved changes again when you finish editing.');
            return;
        }
        validateCurrentNote(view);
        if (!view.canWrite || view.draftScope !== note.draftScope) draftAccessChanged = true;
        if (applying && view.canWrite && view.revision === previous.view.revision &&
            view.lifecycleGeneration === previous.view.lifecycleGeneration &&
            view.format === previous.view.format && view.text === previous.view.text &&
            view.maxBytes === previous.view.maxBytes) {
            invalidateHistory();
            conflict = false;
            failure = '';
            refreshMetadata = false;
            showNote(view, previous.text);
            storedDrafts?.checkpoint(true);
            textarea.focus();
        } else {
            showReview(view, applying);
        }
    } catch (error) {
        if (requestId !== reviewRequest) return;
        if (!stopAfterReadError(error)) clearReview(error.message || 'The saved note could not be opened.');
    } finally {
        if (requestId === reviewRequest) reviewing = false;
        updateControls();
    }
}

function downloadText(text, name, format) {
    const type = format === 'markdown' ? 'text/markdown' : 'text/plain';
    const url = URL.createObjectURL(new Blob([text], { type: `${type};charset=utf-8` }));
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function downloadCurrentNote() {
    if (!note || unavailable || downloading) return;
    downloading = true;
    fileStatus.textContent = 'Fetching saved note…';
    updateControls();
    try {
        const view = await request();
        if (unavailable) return;
        validateCurrentNote(view);
        downloadText(view.text, view.name, view.format);
        fileStatus.textContent = `Downloaded revision ${view.revision}.`;
    } catch (error) {
        if (!unavailable && !stopAfterReadError(error))
            fileStatus.textContent = error.message || 'Could not download the saved note.';
    } finally {
        downloading = false;
        updateControls();
    }
}

async function importNoteText() {
    const file = importFile.files[0];
    importFile.value = '';
    if (!file || importing || !canImport()) return;
    const target = note;
    importing = true;
    updateControls();
    try {
        if (!/\.(md|txt)$/iu.test(file.name) ||
            !['', 'text/plain', 'text/markdown', 'text/x-markdown', 'application/octet-stream'].includes(file.type))
            throw new Error('Choose a Markdown (.md) or plain-text (.txt) file.');
        if (file.size > note.maxBytes) throw new Error('The imported file exceeds 256 KiB.');

        const bytes = await file.arrayBuffer();
        if (unavailable) return;
        if (target !== note || !canImport()) throw new Error('The note changed. Open the current note before importing.');
        let text;
        try {
            text = normalized(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
        } catch {
            throw new Error('Choose a file encoded as UTF-8.');
        }
        if (/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/u.test(text))
            throw new Error('The file contains unsupported control characters.');
        if (exceedsLimit(text, lineEnding, note.maxBytes))
            throw new Error('The imported text exceeds 256 KiB with this note’s line endings.');
        if (!window.confirm(dirty() ? 'Replace the editor text, including your unsaved changes, with this file?' :
            'Replace the editor text with this file?')) {
            fileStatus.textContent = 'Import canceled.';
            return;
        }
        textarea.value = text;
        textarea.dispatchEvent(new Event('input'));
        textarea.focus();
        fileStatus.textContent = `Imported ${file.name} into the editor.`;
    } catch (error) {
        if (!unavailable) fileStatus.textContent = error.message || 'Could not read the file.';
    } finally {
        importing = false;
        updateControls();
    }
}

save.addEventListener('click', saveNow);
textarea.addEventListener('focus', () => { sourceFocused = true; });
textarea.addEventListener('input', () => {
    ++activity;
    if (!dirty()) {
        manualSave = false;
        recoveredDraft = false;
        if (recoveredBase) {
            recoveredBase = undefined;
            conflict = false;
        }
    }
    if (!comparison.hidden) clearReview(canReview() ? 'The draft changed. Review saved changes again.' : '');
    if (!pendingSave && !pendingRestore) failure = '';
    element('note-copy-status').textContent = '';
    clearTimeout(previewTimer);
    previewTimer = setTimeout(renderCurrent, 120);
    updateControls();
    scheduleSave();
    storedDrafts?.checkpoint();
});
preview.addEventListener('change', event => {
    const checkbox = event.target;
    const position = Number(checkbox.dataset.noteTask);
    if (!Number.isSafeInteger(position) || checkbox.disabled || !canToggleTask() || textarea.value !== renderedDraft) return;
    const marker = textarea.value.slice(position - 1, position + 2);
    if (!/^\[[ xX]\]$/u.test(marker)) return;
    const focusTask = document.activeElement === checkbox;
    textarea.setRangeText(checkbox.checked ? 'x' : ' ', position, position + 1, 'preserve');
    textarea.dispatchEvent(new Event('input'));
    clearTimeout(previewTimer);
    renderCurrent();
    if (focusTask) preview.querySelector(`input[data-note-task="${position}"]`)?.focus();
});
textarea.addEventListener('compositionstart', () => {
    ++activity;
    composing = true;
    clearTimeout(saveTimer);
    updateControls();
});
textarea.addEventListener('compositionend', () => {
    ++activity;
    composing = false;
    updateControls();
    scheduleSave();
    storedDrafts?.checkpoint();
});
document.addEventListener('keydown', event => {
    if (note?.canWrite && (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') {
        event.preventDefault();
        void saveNow();
    }
});
reopen.addEventListener('click', () => {
    if (!(dirty() || pendingRestore || composing) ||
        window.confirm('Reopen this note and clear any unsaved changes in this tab?')) window.location.reload();
});
element('note-copy').addEventListener('click', async () => {
    const output = element('note-copy-status');
    try {
        await navigator.clipboard.writeText(localText());
        output.textContent = 'Local edits copied.';
    } catch {
        textarea.focus();
        textarea.select();
        output.textContent = 'Press Ctrl+C or Command+C to copy the selected text.';
    }
});
element('note-download').addEventListener('click', () => {
    if (dirty()) downloadText(localText(), note.name.replace(/(\.[^.]+)$/u, '-local$1'), note.format);
});
reviewButton.addEventListener('click', () => reviewSavedNote());
apply.addEventListener('click', () => reviewSavedNote(true));
element('note-review-close').addEventListener('click', () => {
    clearReview();
    updateControls();
    (reviewButton.hidden ? textarea : reviewButton).focus();
});
downloadSaved.addEventListener('click', downloadCurrentNote);
importButton.addEventListener('click', () => {
    if (canImport()) importFile.click();
});
importFile.addEventListener('change', importNoteText);
history.addEventListener('toggle', () => {
    ++activity;
    if (history.open && listVersion === undefined && !historyLoading) void loadHistory();
    updateControls();
    if (!history.open && refreshNeeded()) schedulePoll(syncFailed ? retryDelay : 0);
});
element('history-refresh').addEventListener('click', () => loadHistory());
more.addEventListener('click', () => loadHistory(true));
restore.addEventListener('click', restoreRevision);

function canStageDraft(version, currentVersion) {
    return note?.canWrite && !dirty() && !writing && !composing && !conflict && !failure &&
        !pendingRestore && !unavailable && !refreshMetadata && !draftAccessChanged && !importing && isRevision(version) &&
        isRevision(currentVersion) && BigInt(currentVersion) >= BigInt(note.revision) &&
        BigInt(version) <= BigInt(currentVersion);
}

function draftText(changes) {
    if (typeof changes.text !== 'string') throw new Error('The saved draft does not contain note text.');
    return changes.text;
}

async function stageDraft(changes, version, stillOpen, currentVersion) {
    const text = normalized(draftText(changes));
    const before = activity;
    const original = note;
    const ready = () => original === note && before === activity && stillOpen() && canStageDraft(version, currentVersion);
    if (!ready()) throw new Error('The editor changed. Review the draft again.');

    let view = note;
    let base;
    if (version !== note.revision || version !== currentVersion || refreshNeeded()) {
        if (version === note.revision) {
            base = { revision: version, text: savedText };
        } else {
            const previous = await request('/versions/' + encodeURIComponent(version)).catch(error => {
                if ([404, 413, 415, 422].includes(error.status))
                    throw new Error('The original revision is unavailable. Export the draft to keep a copy.');
                if (ready()) stopAfterReadError(error);
                throw error;
            });
            if (previous.lifecycleGeneration !== original.lifecycleGeneration || previous.format !== original.format ||
                previous.revision !== version || typeof previous.text !== 'string')
                throw new Error('The original revision is unavailable. Export the draft to keep a copy.');
            base = { revision: version, text: normalized(previous.text) };
        }
        try {
            view = await request();
        } catch (error) {
            if (ready()) stopAfterReadError(error);
            throw error;
        }
        if (!ready()) throw new Error('The editor changed. Review the draft again.');
        validateCurrentNote(view);
        if (!view.canWrite || view.draftScope !== original.draftScope) {
            draftAccessChanged = true;
            updateControls();
            throw new Error('Editing access changed. Reopen the note.');
        }
        if (BigInt(view.revision) < BigInt(currentVersion))
            throw new Error('The saved note has not caught up. Review the draft again.');
    }

    if (text === normalized(view.text)) throw new Error('These edits already match the saved note. You can discard the draft.');
    const stale = version !== view.revision;
    ++activity;
    if (view !== note) invalidateHistory();
    conflict = stale;
    recoveredDraft = true;
    showNote(view, text, stale ? base : undefined);
    storedDrafts?.checkpoint();
}

function mountDraftRecovery() {
    if (!note.canWrite || !note.draftScope || storedDrafts) return;
    storedDrafts = startDraftRecovery({
        endpoint: api.href + '/draft-key', status, stage: true,
        snapshot: () => ({ csrfToken: note.csrfToken, draftScope: note.draftScope,
            version: recoveredBase?.revision ?? note.revision }),
        capture: () => textarea.value !== savedText ? { text: localText() } : undefined,
        describe: draftText,
        busy: () => writing || composing || pendingSave !== null,
        canRestore: canStageDraft,
        restore: stageDraft,
    });
}

function showNote(view, localDraft, base) {
    clearReview();
    if (note?.draftScope !== view.draftScope) {
        storedDrafts?.destroy();
        storedDrafts = undefined;
    }
    if (note?.lifecycleGeneration !== view.lifecycleGeneration && discussions) {
        discussions.destroy();
        discussions = undefined;
        sourceFocused = false;
    }
    note = view;
    draftAccessChanged = false;
    recoveredBase = base;
    element('note-name').textContent = note.name;
    document.title = `${note.name} | CellBridge Notes`;
    const markdown = note.format === 'markdown';
    element('note-label').textContent = markdown ? 'Markdown source' : 'Note text';
    element('note-preview-heading').textContent = note.canWrite ? 'Preview' : 'Note content';
    const showSource = note.canWrite || Boolean(note.discussionVersion);
    source.hidden = !showSource;
    previewPane.hidden = showSource && !markdown;
    workspace.dataset.split = String(showSource && markdown);
    adoptText(note.text);
    manualSave = localDraft !== undefined && localDraft !== savedText;
    if (manualSave) {
        textarea.value = localDraft;
        renderCurrent();
    } else recoveredDraft = false;
    workspace.hidden = false;
    history.hidden = false;
    mountDraftRecovery();
    updateControls();
    if (!discussions && note.discussionVersion) {
        discussions = mountDiscussions({
            snapshot: discussionSnapshot,
            readSelection: readDiscussionSelection,
            jumpTo: jumpToDiscussion,
            toolbar: element('note-actions'),
            reviewEnabled: false,
            openSavedLocation: openSavedDiscussionLocation,
            onReadAccessLost: stopAfterReadError,
        });
    }
}

function invalidateHistory() {
    ++historyRequest;
    historyLoading = false;
    listVersion = undefined;
    versions.replaceChildren();
    more.hidden = true;
    historyStatus.textContent = '';
    element('history-preview').replaceChildren();
    element('history-location').replaceChildren();
    clearSelection();
}

function stopSync(message) {
    unavailable = message;
    discussions?.destroy();
    discussions = undefined;
    clearTimeout(saveTimer);
    clearTimeout(previewTimer);
    clearTimeout(pollTimer);
    pollRequest?.abort();
    clearReview();
    fileStatus.textContent = '';
    invalidateHistory();
    history.hidden = true;
    previewPane.hidden = true;
    preview.replaceChildren();
    workspace.dataset.split = 'false';
    if (note) note.text = '';
    if (!dirty() && !composing) {
        workspace.hidden = true;
        savedText = '';
        textarea.value = '';
    }
    updateControls();
}

function stopAfterReadError(error) {
    if ([401, 403, 404].includes(error.status)) {
        stopSync('This note is no longer available to you.');
        return true;
    }
    if ([413, 415, 422].includes(error.status)) {
        stopSync(error.message);
        return true;
    }
    return false;
}

function schedulePoll(delay = pollInterval) {
    if (!changeFeed || pollRequest || unavailable || document.hidden) return;
    clearTimeout(pollTimer);
    pollTimer = setTimeout(pollChanges, delay);
}

function resetCursor() {
    cursor = null;
    refreshMetadata = true;
    if (!comparison.hidden) clearReview('The note changed. Review saved changes again.');
}

async function pollFeed(signal) {
    const url = new URL(changeFeed);
    if (cursor !== null) url.searchParams.set('cursor', cursor);
    let page;
    try {
        page = await readJson(url.href, signal);
    } catch (error) {
        if (error.status !== 400 || cursor === null || signal.aborted) throw error;
        resetCursor();
        return true;
    }
    signal.throwIfAborted();
    if (page.resetRequired === true && cursor !== null) {
        resetCursor();
        return true;
    }
    if (page.resetRequired !== false || typeof page.hasMore !== 'boolean' || !Array.isArray(page.changes) ||
        typeof page.cursor !== 'string' || page.cursor.length === 0 ||
        (cursor === null && (page.changes.length !== 0 || page.hasMore)) ||
        page.changes.some(change => change?.kind !== 'invalidated' &&
            (change?.kind !== 'saved' || !isRevision(change.revision))))
        throw new Error('Invalid document change page.');

    for (const change of page.changes) {
        if (change.kind === 'invalidated') refreshMetadata = true;
        else if (BigInt(change.revision) > observedRevision) observedRevision = BigInt(change.revision);
    }
    if (!comparison.hidden && page.changes.some(change => change.kind === 'invalidated' ||
        (review && BigInt(change.revision) > BigInt(review.view.revision))))
        clearReview('The note changed. Review saved changes again.');
    cursor = page.cursor;
    return page.hasMore;
}

function canRefresh() {
    return !document.hidden && !dirty() && !composing && !writing && !history.open && !conflict &&
        !failure && !pendingRestore && !unavailable;
}

function validDiscussionVersion(value) {
    return typeof value === 'string' && /^[A-Za-z0-9_-]{43}$/u.test(value);
}

function validateCurrentNote(view) {
    if (!isRevision(view.revision) || !isRevision(view.lifecycleGeneration) || typeof view.text !== 'string' ||
        typeof view.name !== 'string' || typeof view.canWrite !== 'boolean' ||
        (view.format !== 'text' && view.format !== 'markdown') || !Number.isSafeInteger(view.maxBytes) ||
        view.maxBytes <= 0 ||
        (view.discussionVersion != null && !validDiscussionVersion(view.discussionVersion)) ||
        ((view.canWrite || view.discussionVersion) && (typeof view.csrfToken !== 'string' || !view.csrfToken)))
        throw new Error('The server did not return a valid note.');

    if (note) {
        if (BigInt(view.lifecycleGeneration) < BigInt(note.lifecycleGeneration) ||
            (view.lifecycleGeneration === note.lifecycleGeneration &&
                (BigInt(view.revision) < BigInt(note.revision) || BigInt(view.revision) < observedRevision)))
            throw new Error('The saved note has not caught up to the change feed.');
    }
}

async function readCurrentNote(signal) {
    const before = activity;
    const view = await request('', undefined, signal);
    signal?.throwIfAborted();
    if (signal && document.hidden) return;
    if (note && (!canRefresh() || before !== activity)) return;
    validateCurrentNote(view);
    if (note) {
        if (view.lifecycleGeneration !== note.lifecycleGeneration) observedRevision = 0n;
        invalidateHistory();
    }
    refreshMetadata = false;
    showNote(view);
}

async function pollChanges() {
    if (document.hidden || unavailable || pollRequest) return;
    const controller = new AbortController();
    const { signal } = controller;
    pollRequest = controller;
    let delay = pollInterval;
    try {
        const hasMore = (!note && cursor !== null) ? false : await pollFeed(signal);
        if (document.hidden) return;
        if (hasMore) delay = 0;
        else if (!note || (refreshNeeded() && canRefresh())) {
            const opening = !note;
            updateControls();
            await readCurrentNote(signal);
            if (opening) delay = 0;
        }
        syncFailed = false;
        retryDelay = pollInterval;
    } catch (error) {
        if (signal.aborted) delay = 0;
        else if (!stopAfterReadError(error)) {
            syncFailed = true;
            retryDelay = Math.min(retryDelay * 2, maxPollInterval);
            delay = retryDelay;
        }
    } finally {
        pollRequest = undefined;
        updateControls();
        schedulePoll(delay);
    }
}

if (changeFeed) {
    document.addEventListener('visibilitychange', () => {
        if (document.hidden) {
            clearTimeout(pollTimer);
            pollRequest?.abort();
        } else {
            schedulePoll(syncFailed ? retryDelay : 0);
        }
    });
    void pollChanges();
} else {
    readCurrentNote().catch(error => setStatus('failed', error.message || 'The note could not be opened.'));
}
