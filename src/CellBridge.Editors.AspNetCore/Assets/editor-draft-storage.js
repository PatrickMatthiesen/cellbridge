export const draftBytes = 256 * 1024;
export const draftLifetime = 24 * 60 * 60 * 1000;
const maxDrafts = 12;
const storeName = 'drafts';

export function openDraftStore(indexedDB) {
    return new Promise((resolve, reject) => {
        const request = indexedDB.open('cellbridge-editor-recovery', 1);
        let blocked = false;
        request.onupgradeneeded = () => request.result.createObjectStore(storeName, { keyPath: 'id' });
        request.onerror = () => reject(request.error);
        request.onblocked = () => {
            blocked = true;
            reject(new Error('Draft storage is busy.'));
        };
        request.onsuccess = () => {
            const db = request.result;
            if (blocked) return db.close();
            db.onversionchange = () => db.close();
            resolve(draftStore(db));
        };
    });
}

function draftStore(db) {
    function update(run) {
        return new Promise((resolve, reject) => {
            const transaction = db.transaction(storeName, 'readwrite');
            const store = transaction.objectStore(storeName);
            const request = store.getAll();
            let result;
            let failure;
            transaction.oncomplete = () => resolve(result);
            transaction.onabort = () => reject(failure ?? transaction.error);
            request.onsuccess = () => {
                try {
                    const now = Date.now();
                    const records = request.result.filter(record => {
                        if (Number.isSafeInteger(record.expiresAt) && record.expiresAt > now &&
                            record.expiresAt <= now + draftLifetime) return true;
                        store.delete(record.id);
                        return false;
                    });
                    result = run(store, records);
                } catch (error) {
                    failure = error;
                    transaction.abort();
                }
            };
        });
    }

    return {
        list: scope => update((_, records) => records.filter(record => record.scope === scope)),
        replace: (id, expected, record) => update((store, records) => {
            const current = records.find(item => item.id === id);
            if (current?.stamp !== expected) return false;
            if (record) {
                if (!current && records.length >= maxDrafts) throw new Error('Draft storage is full.');
                store.put(record);
            } else if (current) store.delete(id);
            return true;
        }),
    };
}

export async function draftKey(crypto, encoded) {
    if (typeof encoded !== 'string' || !/^[\w-]{43}$/.test(encoded)) throw new Error('Invalid draft key.');
    const bytes = Uint8Array.from(atob(encoded.replaceAll('-', '+').replaceAll('_', '/')), letter => letter.charCodeAt(0));
    return crypto.subtle.importKey('raw', bytes, 'AES-GCM', false, ['encrypt', 'decrypt']);
}

const binding = ({ id, scope, envelope, stamp, expiresAt, updatedAt }) =>
    new TextEncoder().encode(JSON.stringify([1, id, scope, envelope, stamp, expiresAt, updatedAt]));

export async function sealDraft(crypto, key, record, draft) {
    const bytes = new TextEncoder().encode(JSON.stringify(draft));
    if (bytes.length > draftBytes) throw new Error('These edits exceed the 256 KiB recovery limit.');
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const ciphertext = await crypto.subtle.encrypt({ name: 'AES-GCM', iv, additionalData: binding(record) }, key, bytes);
    return { ...record, iv, ciphertext };
}

export async function openDraft(crypto, key, record) {
    if (record.iv?.byteLength !== 12 || !(record.ciphertext?.byteLength <= draftBytes + 16))
        throw new Error('Invalid draft data.');
    const bytes = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: record.iv, additionalData: binding(record) }, key,
        record.ciphertext);
    const draft = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
    if (typeof draft?.version !== 'string' || !draft.changes) throw new Error('Invalid draft data.');
    return draft;
}
