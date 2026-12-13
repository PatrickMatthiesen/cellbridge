'use strict';

(() => {
    const signInMessage = 'Sign in again from the library to open or save this workbook.';

    /** @param {number} status @param {string} message */
    function workbookError(status, message) {
        return Object.assign(new Error(message), { status });
    }

    globalThis.WorkbookClient = class WorkbookClient {
        #endpoint;

        /** @param {string} id @param {string} [apiUrl] */
        constructor(id, apiUrl) {
            if (typeof id !== 'string' || id.length !== 36 ||
                !/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(id)) {
                throw workbookError(400, 'A canonical workbook ID is required.');
            }
            if (apiUrl === undefined) {
                this.#endpoint = '/api/workbooks/' + id;
                return;
            }

            const invalidUrl = 'A same-origin workbook API URL is required.';
            if (typeof apiUrl !== 'string' || !apiUrl.trim()) {
                throw workbookError(400, invalidUrl);
            }
            let endpoint;
            try {
                endpoint = new URL(apiUrl, location.href);
            } catch {
                throw workbookError(400, invalidUrl);
            }
            if (endpoint.origin !== location.origin ||
                (endpoint.protocol !== 'http:' && endpoint.protocol !== 'https:') ||
                endpoint.username || endpoint.password) {
                throw workbookError(400, invalidUrl);
            }
            this.#endpoint = endpoint.href;
        }

        /** @param {AbortSignal} [signal] */
        async read(signal) {
            return this.#request(undefined, signal);
        }

        /** @param {string} version @param {readonly WorkbookChange[]} changes @param {string} csrfToken */
        async save(version, changes, csrfToken) {
            return this.#request({ version, changes, csrfToken });
        }

        /**
         * @param {{ version: string, changes: readonly WorkbookChange[], csrfToken: string }} [edit]
         * @param {AbortSignal} [signal]
         * @returns {Promise<WorkbookView>}
         */
        async #request(edit, signal) {
            let response;
            try {
                const headers = new Headers({ Accept: 'application/json' });
                let body;
                if (edit) {
                    const { version, changes, csrfToken } = edit;
                    headers.set('Content-Type', 'application/json');
                    headers.set('X-CellBridge-CSRF', csrfToken);
                    body = JSON.stringify({ version, changes });
                }
                response = await fetch(this.#endpoint, {
                    method: edit ? 'POST' : 'GET',
                    mode: 'same-origin',
                    credentials: 'same-origin',
                    cache: 'no-store',
                    redirect: 'manual',
                    headers,
                    body,
                    signal
                });
            } catch {
                throw workbookError(0, 'Could not complete the workbook request.');
            }

            if (response.type === 'opaqueredirect' || (response.status >= 300 && response.status < 400)) {
                if (edit) throw workbookError(response.status, 'The workbook save request was redirected.');
                throw workbookError(401, signInMessage);
            }

            /** @type {(WorkbookView & { error?: unknown }) | null} */
            const data = await response.json().catch(() => null);
            if (!response.ok) {
                const fallback = response.status === 401 ? signInMessage
                    : response.status === 409 ? 'A newer workbook version is available.'
                    : response.status === 423 ? 'The workbook is locked. Try saving again shortly.'
                    : 'The server could not complete the workbook request.';
                const message = typeof data?.error === 'string' && data.error.trim() ? data.error : fallback;
                throw workbookError(response.status, message);
            }

            if (typeof data?.name !== 'string' || typeof data.version !== 'string' ||
                typeof data.canWrite !== 'boolean' || typeof data.canEdit !== 'boolean' || typeof data.csrfToken !== 'string' ||
                (data.presenceScope != null && typeof data.presenceScope !== 'string') ||
                !Array.isArray(data.sheets) || !data.sheets.every(sheet =>
                    typeof sheet?.name === 'string' && Array.isArray(sheet.cells) && sheet.cells.every(cell =>
                        typeof cell?.address === 'string' && typeof cell.value === 'string' &&
                        (cell.formula === null || typeof cell.formula === 'string') && typeof cell.readOnly === 'boolean'))) {
                throw workbookError(response.status, 'The server did not return a workbook.');
            }
            return data;
        }
    };
})();
