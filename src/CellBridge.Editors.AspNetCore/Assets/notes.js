import { renderNote } from './notes-preview.js';

const api = document.body.dataset.notesApi;
const element = id => document.getElementById(id);
const workspace = element('note-workspace');
const source = element('note-source');
const textarea = element('note-text');
const preview = element('note-preview');
const previewPane = element('note-preview-pane');
const status = element('note-status');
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
const newOperation = () => Array.from(crypto.getRandomValues(new Uint8Array(16)),
    byte => byte.toString(16).padStart(2, '0')).join('');
const lineBreaks = /\r\n?/gu;

let note;
let savedText = '';
let lineEnding = '\n';
let saveTimer;
let previewTimer;
let writing = false;
let conflict = false;
let failure = '';
let pendingSave = null;
let pendingRestore = null;
let selectedRevision = null;
let nextOffset;
let listVersion;
let historyRequest = 0;
let previewRequest = 0;

class RequestError extends Error {
    constructor(response, body) {
        super(body?.error || 'The note request failed. Try again.');
        this.status = response.status;
    }
}

async function request(path = '', command) {
    const response = await fetch(api + path, command ? {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'X-CellBridge-CSRF': note.csrfToken },
        body: JSON.stringify(command),
    } : { headers: { Accept: 'application/json' } });
    const body = await response.json().catch(() => null);
    if (!response.ok) throw new RequestError(response, body);
    if (!body) throw new Error('The server did not return a note response. Check your sign-in and try again.');
    return body;
}

function dirty() {
    return note?.canWrite && (textarea.value !== savedText || pendingSave !== null);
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
    save.hidden = !note.canWrite;
    save.disabled = !unsaved || writing || conflict || tooLarge;
    save.textContent = failure ? 'Retry save' : 'Save now';
    textarea.readOnly = writing && pendingRestore !== null;
    recovery.hidden = !unsaved && !conflict;
    element('note-copy').hidden = !unsaved;
    element('note-download').hidden = !unsaved;
    reopen.hidden = !conflict;
    if (unsaved) window.addEventListener('beforeunload', beforeUnload);
    else window.removeEventListener('beforeunload', beforeUnload);
    restore.hidden = !note.canWrite || !selectedRevision || selectedRevision.revision === note.revision;
    restore.disabled = unsaved || writing || conflict;

    if (conflict) setStatus('conflict', unsaved
        ? 'The note changed. Your edits are still here. Copy or download them before reopening.'
        : 'The note changed. Reopen it before making more changes.');
    else if (writing) setStatus('saving', pendingRestore ? 'Restoring revision…' : 'Saving changes…');
    else if (tooLarge) setStatus('failed', 'Changes are unsaved. Reduce the note to 256 KiB or download your edits.');
    else if (failure) setStatus('failed', unsaved ? `Changes are unsaved. ${failure}` : failure);
    else if (unsaved) setStatus('dirty', 'Unsaved changes');
    else setStatus('ready', note.canWrite ? 'Saved' : 'Read only');
}

function setStatus(state, message) {
    status.dataset.state = state;
    if (status.textContent !== message) status.textContent = message;
}

function renderCurrent() {
    if (!previewPane.hidden) {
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
    textarea.value = savedText;
    renderCurrent();
}

function scheduleSave() {
    clearTimeout(saveTimer);
    if (dirty() && !writing && !conflict && !failure && !oversized())
        saveTimer = setTimeout(saveNow, autosaveDelay);
}

function fence(command) {
    return { ...command, operationId: newOperation(), lifecycleGeneration: note.lifecycleGeneration, revision: note.revision };
}

function acceptVersion(version) {
    if (version.lifecycleGeneration !== note.lifecycleGeneration || !/^[1-9][0-9]*$/u.test(version.revision))
        throw new Error('The server did not confirm the saved revision. Try again.');
    note.revision = version.revision;
}

function writeFailed(error) {
    conflict = error.status === 409;
    failure = error instanceof RequestError ? error.message : 'The server did not confirm the change. Try again.';
}

async function saveNow() {
    clearTimeout(saveTimer);
    if (!dirty() || writing || conflict || oversized()) return;

    pendingRestore = null;
    pendingSave ??= { local: textarea.value, command: fence({ text: localText() }) };
    failure = '';
    writing = true;
    updateControls();
    try {
        acceptVersion(await request('', pendingSave.command));
        savedText = pendingSave.local;
        pendingSave = null;
    } catch (error) {
        writeFailed(error);
        // Keep the command when the server may have accepted it. A retry uses the same operation ID.
        if (error.status >= 400 && error.status < 500) pendingSave = null;
    } finally {
        writing = false;
        updateControls();
        scheduleSave();
    }
}

function clearSelection() {
    ++previewRequest;
    selectedRevision = null;
    pendingRestore = null;
    historicalPane.hidden = true;
    updateControls();
}

async function loadHistory(append = false) {
    const loadId = ++historyRequest;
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
        if (loadId === historyRequest) more.disabled = false;
    }
}

async function showRevision(revision) {
    if (writing && pendingRestore) return;
    clearSelection();
    const loadId = previewRequest;
    historyStatus.textContent = 'Opening saved revision…';
    try {
        const view = await request('/versions/' + encodeURIComponent(revision));
        if (loadId !== previewRequest) return;
        if (view.lifecycleGeneration !== note.lifecycleGeneration) {
            conflict = true;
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
    if (!view || dirty() || conflict || writing || !note.canWrite || view.revision === note.revision) return;
    if (!pendingRestore && !window.confirm(`Restore revision ${view.revision}?`)) return;

    pendingRestore ??= fence({});
    writing = true;
    failure = '';
    updateControls();
    try {
        acceptVersion(await request('/versions/' + encodeURIComponent(view.revision) + '/restore', pendingRestore));
        adoptText(view.text);
        historyStatus.textContent = `Restored revision ${view.revision} as revision ${note.revision}.`;
        clearSelection();
    } catch (error) {
        writeFailed(error);
        historyStatus.textContent = failure;
        if (error.status >= 400 && error.status < 500) pendingRestore = null;
    } finally {
        writing = false;
        updateControls();
    }
}

save.addEventListener('click', saveNow);
textarea.addEventListener('input', () => {
    if (!pendingSave) failure = '';
    element('note-copy-status').textContent = '';
    clearTimeout(previewTimer);
    previewTimer = setTimeout(renderCurrent, 120);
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
    if (!dirty() || window.confirm('Reopen this note and clear the local edits from this tab?')) window.location.reload();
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
    if (history.open && historyRequest === 0) void loadHistory();
});
element('history-refresh').addEventListener('click', () => {
    if (!writing || !pendingRestore) void loadHistory();
});
more.addEventListener('click', () => {
    if (!writing || !pendingRestore) void loadHistory(true);
});
restore.addEventListener('click', restoreRevision);

async function openNote() {
    try {
        note = await request();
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
    } catch (error) {
        setStatus('failed', error.message || 'The note could not be opened.');
    }
}

void openNote();
