// jsdom has no IndexedDB. Model the request and commit ordering used by the draft store.
export function draftIndex() {
    const records = new Map();
    const index = {
        open() {
            const request = {
                result: {
                    transaction() {
                        const transaction = {
                            abort() { this.aborted = true; this.onabort(); },
                            objectStore: () => ({
                                getAll() {
                                    const read = {};
                                    queueMicrotask(() => {
                                        read.result = structuredClone([...records.values()]);
                                        read.onsuccess();
                                        if (!transaction.aborted) transaction.oncomplete();
                                    });
                                    return read;
                                },
                                put(record) {
                                    if (index.failWrite) throw new DOMException('Draft quota exceeded.', 'QuotaExceededError');
                                    records.set(record.id, structuredClone(record));
                                },
                                delete: id => records.delete(id),
                            }),
                        };
                        return transaction;
                    },
                },
            };
            queueMicrotask(() => request.onsuccess());
            return request;
        },
    };
    return { index, records };
}
