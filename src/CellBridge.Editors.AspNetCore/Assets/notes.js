import { renderNote } from './notes-preview.js';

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

let note;
let savedText = '';
let lineEnding = '\n';
let saveTimer;
let previewTimer;
let writing = false;
let composing = false;
let activity = 0;
let conflict = false;
let failure = '';
let unavailable = '';
let pendingSave = null;
let pendingRestore = null;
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

function localText() {
    return textarea.value.replaceAll('\n', lineEnding);
}

function oversized() {
    return textarea.value.length > note.maxBytes || encoder.encode(localText()).length > note.maxBytes;
}

function beforeUnload(event) {
    event.preventDefault();
    event.returnValue = '';
}

function updateControls() {
    const unsaved = dirty();
    const tooLarge = unsaved && oversized();
    const outdated = refreshNeeded();
    const canWrite = note?.canWrite && !unavailable;
    save.hidden = !canWrite;
    save.disabled = !canWrite || !unsaved || writing || composing || conflict || pendingRestore !== null ||
        (!pendingSave && (tooLarge || outdated));
    save.textContent = failure ? 'Retry save' : 'Save now';
    textarea.readOnly = Boolean(unavailable || pendingRestore);
    recovery.hidden = !unsaved && !conflict && !outdated && !unavailable;
    element('note-copy').hidden = !unsaved;
    element('note-download').hidden = !unsaved;
    reopen.hidden = !conflict && !outdated && !unavailable;
    reopen.disabled = writing;
    if (unsaved || pendingRestore || composing) window.addEventListener('beforeunload', beforeUnload);
    else window.removeEventListener('beforeunload', beforeUnload);
    restore.hidden = !canWrite || !selectedRevision || selectedRevision.revision === note.revision;
    restore.disabled = unsaved || writing || composing || conflict || (outdated && !pendingRestore);
    restore.textContent = pendingRestore && !writing ? 'Retry restore' : 'Restore this revision';
    more.disabled = pendingRestore !== null || historyLoading;
    element('history-refresh').disabled = pendingRestore !== null;

    if (unavailable) setStatus('unavailable', unsaved
        ? `${unavailable} Copy or download your local edits before reopening.`
        : unavailable);
    else if (!note) setStatus('opening', 'Opening note…');
    else if (conflict) setStatus('conflict', unsaved
        ? 'The note changed. Your edits are still here. Copy or download them before reopening.'
        : 'The note changed. Reopen it before making more changes.');
    else if (writing) setStatus('saving', pendingRestore ? 'Restoring revision…' : 'Saving changes…');
    else if (tooLarge) setStatus('failed', 'Changes are unsaved. Reduce the note to 256 KiB or download your edits.');
    else if (failure) setStatus('failed', unsaved ? `Changes are unsaved. ${failure}` : failure);
    else if (unsaved) setStatus('dirty', 'Unsaved changes');
    else setStatus('ready', note.canWrite ? 'Saved' : 'Read only');

    let message = '';
    if (!unavailable && outdated && !writing && !conflict) {
        if (pendingSave || pendingRestore)
            message = 'The note is out of date. Retry the pending change to confirm whether it was saved.';
        else if (unsaved || composing)
            message = 'The note is out of date. Copy or download your local edits before reopening.';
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
    if (!unavailable && !previewPane.hidden) {
        if (note.canWrite && oversized()) {
            preview.textContent = 'Preview is available for notes up to 256 KiB.';
        } else {
            renderNote(preview, note.canWrite ? textarea.value : note.text, note.format);
        }
    }
}

function adoptText(text) {
    note.text = text;
    lineEnding = text.match(lineBreaks)?.[0] ?? '\n';
    if (lineEnding === '\r' && text.includes('\n')) lineEnding = '\n';
    if (lineEnding === '\r\n' && text.replaceAll('\r\n', '').match(/[\r\n]/u)) lineEnding = '\n';
    savedText = text.replace(lineBreaks, '\n');
    if (textarea.value !== savedText) textarea.value = savedText;
    renderCurrent();
}

function scheduleSave() {
    clearTimeout(saveTimer);
    if (note?.canWrite && dirty() && !writing && !composing && !conflict && !failure && !unavailable &&
        !pendingRestore && !refreshNeeded() && !oversized())
        saveTimer = setTimeout(saveNow, autosaveDelay);
}

function fence(command) {
    return { ...command, operationId: newOperation(), lifecycleGeneration: note.lifecycleGeneration, revision: note.revision };
}

function acceptVersion(version) {
    if (version.lifecycleGeneration !== note.lifecycleGeneration || !isRevision(version.revision) ||
        BigInt(version.revision) < BigInt(note.revision))
        throw new Error('The server did not confirm the saved revision. Try again.');
    note.revision = version.revision;
}

function writeFailed(error) {
    conflict = error.status === 409;
    failure = error instanceof RequestError ? error.message : 'The server did not confirm the change. Try again.';
}

function writeRejected(error, retrying) {
    // A rejection of a retry does not establish the outcome of an earlier request.
    return error.status === 409 || (!retrying && error.status >= 400 && error.status < 500 && error.status !== 408);
}

async function saveNow() {
    clearTimeout(saveTimer);
    if (!note?.canWrite || !dirty() || writing || composing || conflict || unavailable || pendingRestore ||
        (!pendingSave && (refreshNeeded() || oversized()))) return;

    const retrying = pendingSave !== null;
    pendingSave ??= { local: textarea.value, command: fence({ text: localText() }) };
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
    } catch (error) {
        if (unavailable) return;
        writeFailed(error);
        // Keep the command when the server may have accepted it. A retry uses the same operation ID.
        if (writeRejected(error, retrying)) pendingSave = null;
    } finally {
        writing = false;
        updateControls();
        scheduleSave();
    }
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

async function showRevision(revision) {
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
        historicalPane.hidden = false;
        historyStatus.textContent = note.canWrite && dirty()
            ? 'Save your edits before restoring a revision.'
            : view.revision === note.revision ? 'This revision is current.' : '';
        updateControls();
        heading.focus();
    } catch (error) {
        if (loadId === previewRequest) historyStatus.textContent = error.message || 'The saved revision could not be opened.';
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

save.addEventListener('click', saveNow);
textarea.addEventListener('input', () => {
    ++activity;
    if (!pendingSave && !pendingRestore) failure = '';
    element('note-copy-status').textContent = '';
    clearTimeout(previewTimer);
    previewTimer = setTimeout(renderCurrent, 120);
    updateControls();
    scheduleSave();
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
    const url = URL.createObjectURL(new Blob([localText()], { type: 'text/plain;charset=utf-8' }));
    const link = document.createElement('a');
    link.href = url;
    link.download = note.name.replace(/(\.[^.]+)$/u, '-local$1');
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
});
history.addEventListener('toggle', () => {
    ++activity;
    if (history.open && listVersion === undefined && !historyLoading) void loadHistory();
    updateControls();
    if (!history.open && refreshNeeded()) schedulePoll(syncFailed ? retryDelay : 0);
});
element('history-refresh').addEventListener('click', () => loadHistory());
more.addEventListener('click', () => loadHistory(true));
restore.addEventListener('click', restoreRevision);

function showNote(view) {
    note = view;
    element('note-name').textContent = note.name;
    document.title = `${note.name} | CellBridge Notes`;
    const markdown = note.format === 'markdown';
    element('note-label').textContent = markdown ? 'Markdown source' : 'Note text';
    element('note-preview-heading').textContent = note.canWrite ? 'Preview' : 'Note content';
    source.hidden = !note.canWrite;
    previewPane.hidden = note.canWrite && !markdown;
    workspace.dataset.split = String(note.canWrite && markdown);
    adoptText(note.text);
    workspace.hidden = false;
    history.hidden = false;
    updateControls();
}

function invalidateHistory() {
    ++historyRequest;
    historyLoading = false;
    listVersion = undefined;
    versions.replaceChildren();
    more.hidden = true;
    historyStatus.textContent = '';
    element('history-preview').replaceChildren();
    clearSelection();
}

function stopSync(message) {
    unavailable = message;
    clearTimeout(saveTimer);
    clearTimeout(previewTimer);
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

function schedulePoll(delay = pollInterval) {
    if (!changeFeed || pollRequest || unavailable || document.hidden) return;
    clearTimeout(pollTimer);
    pollTimer = setTimeout(pollChanges, delay);
}

function resetCursor() {
    cursor = null;
    refreshMetadata = true;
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
    cursor = page.cursor;
    return page.hasMore;
}

function canRefresh() {
    return !document.hidden && !dirty() && !composing && !writing && !history.open && !conflict &&
        !failure && !pendingRestore && !unavailable;
}

async function readCurrentNote(signal) {
    const before = activity;
    const view = await request('', undefined, signal);
    signal?.throwIfAborted();
    if (signal && document.hidden) return;
    if (note && (!canRefresh() || before !== activity)) return;
    if (!isRevision(view.revision) || !isRevision(view.lifecycleGeneration) || typeof view.text !== 'string' ||
        typeof view.name !== 'string' || typeof view.canWrite !== 'boolean' ||
        (view.format !== 'text' && view.format !== 'markdown') || !Number.isSafeInteger(view.maxBytes) ||
        (view.canWrite && (typeof view.csrfToken !== 'string' || !view.csrfToken)))
        throw new Error('The server did not return a valid note.');

    if (note) {
        const sameLifecycle = view.lifecycleGeneration === note.lifecycleGeneration;
        if (BigInt(view.lifecycleGeneration) < BigInt(note.lifecycleGeneration) ||
            (sameLifecycle && (BigInt(view.revision) < BigInt(note.revision) || BigInt(view.revision) < observedRevision)))
            throw new Error('The saved note has not caught up to the change feed.');
        if (!sameLifecycle) observedRevision = 0n;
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
        else if ([401, 403, 404].includes(error.status)) {
            stopSync('This note is no longer available to you.');
        } else if ([413, 415, 422].includes(error.status)) {
            stopSync(error.message);
        } else {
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
