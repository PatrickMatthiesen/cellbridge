import { draftKey, draftLifetime, openDraft, openDraftStore, sealDraft } from './editor-draft-storage.js';

const unavailable = 'Private browser draft storage is unavailable. Keep this tab open or export your local edits.';

export function startDraftRecovery({ endpoint, status, snapshot, capture, describe, canRestore, restore, busy, stage = false }) {
    const scope = snapshot()?.draftScope;
    if (!status || !/^[\w-]{43}$/.test(scope ?? '') || !window.crypto?.subtle || !window.crypto.randomUUID) return;
    const crypto = window.crypto;
    const dialog = document.createElement('dialog');
    dialog.className = 'editor-recovery';
    dialog.id = 'editor-stored-drafts';
    dialog.setAttribute('aria-labelledby', 'editor-stored-drafts-title');
    dialog.innerHTML = `
        <h2 id="editor-stored-drafts-title">Draft recovery</h2>
        <p>Keep encrypted drafts of supported text and cell edits from this tab in this browser for up to 24 hours. Review a draft before recovering it.</p>
        <label><input type="checkbox" data-opt-in> Keep recovery drafts from this tab</label>
        <p role="status" data-storage-status></p>
        <div data-list hidden>
            <label>Draft <select></select></label>
            <button type="button" data-review>Review draft</button>
            <button type="button" data-discard>Discard draft</button>
        </div>
        <label data-review-text hidden>Draft edits<textarea readonly rows="10" spellcheck="false"></textarea></label>
        <p role="status" data-review-status></p>
        <div class="editor-recovery-buttons">
            <button type="button" data-restore hidden>${stage ? 'Recover to editor' : 'Recover and save'}</button>
            <button type="button" data-export hidden>Export as text</button>
            <form method="dialog"><button>Close</button></form>
        </div>`;
    const toggle = dialog.querySelector('[data-opt-in]');
    const storageStatus = dialog.querySelector('[data-storage-status]');
    const list = dialog.querySelector('[data-list]');
    const select = list.querySelector('select');
    const review = dialog.querySelector('[data-review]');
    const discard = dialog.querySelector('[data-discard]');
    const text = dialog.querySelector('textarea');
    const feedback = dialog.querySelector('[data-review-status]');
    const recover = dialog.querySelector('[data-restore]');
    const download = dialog.querySelector('[data-export]');
    const entry = document.createElement('button');
    entry.className = 'editor-draft-button';
    entry.type = 'button';
    entry.textContent = 'Draft recovery';
    entry.setAttribute('aria-haspopup', 'dialog');
    entry.setAttribute('aria-controls', dialog.id);
    const banner = status.closest('.editor-sync-banner');
    if (banner) banner.append(entry);
    else status.after(entry);
    document.body.append(dialog);

    let store;
    let records = [];
    let opened;
    let writer;
    let stagedRecord;
    let timer;
    let writing;
    let pending = false;
    let blocked = false;
    let acting = false;
    let opening = 0;

    const storage = () => store ??= openDraftStore(window.indexedDB).catch(() => {
        store = undefined;
        throw new Error(unavailable);
    });
    const selected = () => records.find(record => record.id === select.value);
    const eligible = (version, currentVersion) => !blocked && snapshot()?.draftScope === scope &&
        (stage || version === currentVersion) && canRestore(version, currentVersion);

    function clearReview() {
        opened = undefined;
        feedback.textContent = text.value = '';
        text.parentElement.hidden = recover.hidden = download.hidden = true;
    }

    async function refresh() {
        const choice = selected();
        records = (await (await storage()).list(scope)).sort((a, b) => b.updatedAt - a.updatedAt);
        entry.textContent = entry.dataset.storageError ? 'Draft recovery needs attention'
            : records.length ? `Draft recovery (${records.length})` : 'Draft recovery';
        if (!dialog.open) return;
        list.hidden = records.length === 0;
        select.replaceChildren(...records.map(record => {
            const option = document.createElement('option');
            option.value = record.id;
            option.textContent = new Date(record.updatedAt).toLocaleString();
            return option;
        }));
        if (records.some(record => record.id === choice?.id)) select.value = choice.id;
        if (opened && selected()?.stamp !== opened) clearReview();
    }

    async function keyRequest(envelope) {
        const data = snapshot();
        if (blocked || data?.draftScope !== scope || !data.csrfToken) throw new Error('Reopen the file to check your access.');
        const response = await fetch(endpoint, {
            method: 'POST', mode: 'same-origin', credentials: 'same-origin', cache: 'no-store', redirect: 'manual',
            signal: AbortSignal.timeout(10000),
            headers: { Accept: 'application/json', 'Content-Type': 'application/json', 'X-CellBridge-CSRF': data.csrfToken },
            body: JSON.stringify({ scope, envelope }),
        });
        if (response.status === 410) throw Object.assign(new Error('This draft expired or its key is unavailable.'), { expired: true });
        if (response.type === 'opaqueredirect' || [400, 401, 403, 404, 409, 413, 415].includes(response.status)) {
            clearReview();
            throw new Error('Reopen the file with the same account and editing access to review drafts.');
        }
        if (!response.ok) throw new Error('Could not check draft access. Try again when connected.');
        const result = await response.json();
        if (blocked || snapshot()?.draftScope !== scope) throw new Error('Editing access changed. Reopen the file.');
        if (!Number.isSafeInteger(result.expiresAt) || result.expiresAt <= Date.now() ||
            typeof result.version !== 'string' || (envelope === undefined && typeof result.envelope !== 'string'))
            throw new Error('The server did not return a valid draft key.');
        return result;
    }

    async function read(record) {
        const result = await keyRequest(record.envelope);
        const key = await draftKey(crypto, result.key);
        const draft = await openDraft(crypto, key, record);
        if (blocked || !(await (await storage()).list(scope)).some(item => item.stamp === record.stamp))
            throw new Error('This draft changed or was removed. Select the latest draft.');
        return { draft, currentVersion: result.version };
    }

    function action(handler) {
        return async () => {
            if (acting) return;
            acting = true;
            toggle.disabled = true;
            try {
                await handler(opening);
            } catch (error) {
                if (dialog.open) feedback.textContent = error?.message || unavailable;
            } finally {
                acting = false;
                toggle.disabled = false;
            }
        };
    }

    async function write() {
        const active = writer;
        if (!active) return;
        const data = snapshot();
        if (data?.draftScope !== scope) return;
        if (Date.now() >= active.expiresAt) {
            writer = undefined;
            toggle.checked = false;
            storageStatus.textContent = 'Draft storage expired. Turn it on again to continue.';
            await refresh();
            return;
        }
        const changes = capture();
        if (!changes && (busy() || !active.stamp)) return;
        const stamp = crypto.randomUUID();
        const record = changes && await sealDraft(crypto, active.key, {
            id: active.id, envelope: active.envelope, expiresAt: active.expiresAt, scope, stamp, updatedAt: Date.now(),
        }, { version: data.version, changes });
        if (!await (await storage()).replace(active.id, active.stamp, record)) {
            writer = undefined;
            toggle.checked = false;
            storageStatus.textContent = 'This draft was removed in another tab. Turn on draft storage to start a new one.';
        } else {
            active.stamp = record ? stamp : undefined;
            delete entry.dataset.storageError;
            storageStatus.textContent = record ? 'Draft saved in this browser.' : 'Draft storage is on for this tab.';
        }
        await refresh();
    }

    async function drain() {
        while (pending && writer) {
            pending = false;
            try {
                await write();
            } catch (error) {
                entry.dataset.storageError = 'true';
                entry.textContent = 'Draft recovery needs attention';
                storageStatus.textContent = `${error?.message || unavailable} Recent edits may only be in this tab.`;
            }
        }
    }

    function checkpoint(immediate = false) {
        if (!writer) return;
        if (!immediate && timer !== undefined) return;
        window.clearTimeout(timer);
        timer = undefined;
        if (!immediate) {
            timer = window.setTimeout(() => checkpoint(true), 150);
            return;
        }
        pending = true;
        writing ??= drain().finally(() => {
            writing = undefined;
            if (pending && writer) checkpoint(true);
        });
    }

    toggle.addEventListener('change', action(async cycle => {
        try {
            if (!toggle.checked) {
                const active = writer;
                writer = undefined;
                await writing;
                if (active?.stamp) await (await storage()).replace(active.id, active.stamp, null);
                delete entry.dataset.storageError;
                storageStatus.textContent = 'Draft storage is off.';
                await refresh();
                return;
            }
            await storage();
            const { key, envelope, expiresAt } = await keyRequest();
            const imported = await draftKey(crypto, key);
            if (cycle !== opening || blocked) return;
            writer = { key: imported, envelope, id: crypto.randomUUID(), expiresAt: Math.min(expiresAt, Date.now() + draftLifetime) };
            storageStatus.textContent = 'Draft storage is on for this tab.';
            checkpoint(true);
        } finally {
            toggle.checked = Boolean(writer);
        }
    }));

    entry.addEventListener('click', () => {
        dialog.showModal();
        opening++;
        void refresh().catch(() => { storageStatus.textContent = unavailable; });
    });
    dialog.addEventListener('keydown', event => event.stopPropagation());
    dialog.addEventListener('cancel', event => { if (acting) event.preventDefault(); });
    dialog.addEventListener('submit', event => { if (acting) event.preventDefault(); });
    dialog.addEventListener('close', () => {
        if (!dialog.open) {
            opening++;
            clearReview();
        }
    });
    select.addEventListener('change', clearReview);

    review.addEventListener('click', action(async cycle => {
        clearReview();
        const record = selected();
        if (!record) return;
        const { draft, currentVersion } = await read(record);
        if (cycle !== opening || selected()?.stamp !== record.stamp || blocked) return;
        opened = record.stamp;
        text.value = describe(draft.changes);
        text.parentElement.hidden = download.hidden = recover.hidden = false;
        recover.disabled = !eligible(draft.version, currentVersion);
        feedback.textContent = !stage && draft.version !== currentVersion ? 'The file changed after this draft. Export the edits to use them manually.'
            : recover.disabled ? 'Finish or save your current edits, then review the draft again.'
            : stage && draft.version !== currentVersion ? 'The saved revision changed. Recover to editor to review against saved changes.'
            : stage ? 'Recover to editor loads these edits for review before you save them.'
            : 'Recover and save writes these edits to the file.';
    }));

    download.addEventListener('click', action(async cycle => {
        const record = selected();
        if (!record || record.stamp !== opened) return;
        const { draft } = await read(record);
        if (cycle !== opening || record.stamp !== opened || blocked) return;
        const url = URL.createObjectURL(new Blob([describe(draft.changes)], { type: 'text/plain;charset=utf-8' }));
        const link = document.createElement('a');
        link.download = 'cellbridge-draft.txt';
        link.href = url;
        link.click();
        window.setTimeout(() => URL.revokeObjectURL(url), 30000);
    }));

    discard.addEventListener('click', action(async cycle => {
        const record = selected();
        if (!record) return;
        try {
            await keyRequest(record.envelope);
        } catch (error) {
            if (!error.expired) throw error;
        }
        if (cycle !== opening || selected()?.stamp !== record.stamp || blocked) return;
        const removed = await (await storage()).replace(record.id, record.stamp, null);
        clearReview();
        await refresh();
        feedback.textContent = removed ? 'Draft discarded.' : 'This draft changed. Review the latest draft before discarding it.';
    }));

    recover.addEventListener('click', action(async cycle => {
        const record = selected();
        if (!record || record.stamp !== opened) return;
        const { draft, currentVersion } = await read(record);
        if (cycle !== opening || record.stamp !== opened || blocked) return;
        if (!eligible(draft.version, currentVersion)) {
            recover.disabled = true;
            feedback.textContent = 'The file or editor changed. Review this draft again before recovering it.';
            return;
        }
        const message = await restore(draft.changes, draft.version, () => cycle === opening && !blocked, currentVersion);
        clearReview();
        if (stage) {
            stagedRecord = record;
            dialog.close();
            return;
        }
        feedback.textContent = message;
        try {
            if (!await (await storage()).replace(record.id, record.stamp, null)) {
                feedback.textContent = message + ' The draft list changed in another tab.';
            }
            await refresh();
        } catch {
            feedback.textContent = message + ' Could not update drafts in browser storage.';
        }
    }));

    function setAccessBlocked(value) {
        if (blocked === value) return;
        blocked = value;
        entry.disabled = blocked;
        if (blocked) {
            opening++;
            clearReview();
            if (dialog.open) dialog.close();
        }
    }

    async function confirmStagedSave() {
        const record = stagedRecord;
        if (!record) return;
        stagedRecord = undefined;
        try {
            await (await storage()).replace(record.id, record.stamp, null);
            await refresh();
        } catch {
            entry.dataset.storageError = 'true';
            entry.textContent = 'Draft recovery needs attention';
            storageStatus.textContent = 'Could not remove the saved draft from browser storage.';
        }
    }

    const listeners = new AbortController();
    window.addEventListener('pagehide', () => {
        if (dialog.open) dialog.close();
        clearReview();
        checkpoint(true);
    }, { signal: listeners.signal });
    document.addEventListener('visibilitychange', () => {
        if (document.visibilityState === 'hidden') {
            if (dialog.open) dialog.close();
            clearReview();
            checkpoint(true);
        } else void refresh().catch(() => {});
    }, { signal: listeners.signal });
    const upkeep = window.setInterval(() => {
        if (writer && Date.now() >= writer.expiresAt) checkpoint(true);
        else void refresh().catch(() => {});
    }, 60 * 60 * 1000);
    void refresh().catch(() => { storageStatus.textContent = unavailable; });
    return {
        checkpoint, setAccessBlocked, confirmStagedSave,
        destroy() {
            setAccessBlocked(true);
            writer = undefined;
            listeners.abort();
            window.clearTimeout(timer);
            window.clearInterval(upkeep);
            entry.remove();
            dialog.remove();
        },
    };
}
