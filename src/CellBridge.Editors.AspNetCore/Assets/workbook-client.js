'use strict';

(() => {
    const signInMessage = 'Sign in again from the library to open or save this workbook.';
    const resultTypes = new Set(['number', 'text', 'boolean', 'error', 'blank', 'date']);

    /** @param {number} status @param {string} message */
    function workbookError(status, message) {
        return Object.assign(new Error(message), { status });
    }

    function validPreviewChart(chart) {
        return chart?.start && chart.end && ['line', 'bar', 'column', 'pie'].includes(chart.kind) &&
            (chart.title == null || typeof chart.title === 'string') &&
            Array.isArray(chart.labels) && chart.labels.every(label => typeof label === 'string') &&
            Array.isArray(chart.series) && chart.series.every(series =>
                typeof series?.name === 'string' && Array.isArray(series.values) &&
                series.values.every(value => value === null || Number.isFinite(value)));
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
            return this.#viewRequest(undefined, signal);
        }

        /** @param {string} version @param {readonly WorkbookChange[]} changes @param {string} csrfToken */
        async save(version, changes, csrfToken) {
            return this.#viewRequest({ version, changes, csrfToken });
        }

        /** @param {string} version @param {WorkbookEdit} edit @param {string} csrfToken */
        async saveEdit(version, edit, csrfToken) {
            return this.#viewRequest({ version, edit, csrfToken });
        }

        /**
         * @param {string} version
         * @param {readonly WorkbookChange[]} changes
         * @param {string} csrfToken
         * @param {AbortSignal} [signal]
         */
        async preview(version, changes, csrfToken, signal) {
            const endpoint = new URL(this.#endpoint, location.href);
            endpoint.pathname = endpoint.pathname.replace(/\/+$/, '') + '/preview';
            endpoint.hash = '';
            const { data, status } = await this.#request({ version, changes, csrfToken }, signal, endpoint.href);
            if (typeof data?.version !== 'string' || !Array.isArray(data.sheets) || !data.sheets.every(sheet =>
                typeof sheet?.name === 'string' && Array.isArray(sheet.cells) && sheet.cells.every(cell =>
                    typeof cell?.address === 'string' && typeof cell.value === 'string' &&
                    resultTypes.has(cell.resultType)) &&
                (sheet.charts == null || Array.isArray(sheet.charts) && sheet.charts.every(validPreviewChart)))) {
                throw workbookError(status, 'The server did not return a workbook preview.');
            }
            return data;
        }

        /**
         * @param {WorkbookWriteRequest} [request]
         * @param {AbortSignal} [signal]
         * @returns {Promise<WorkbookView>}
         */
        async #viewRequest(request, signal) {
            const { data, status } = await this.#request(request, signal);
            if (typeof data?.name !== 'string' || typeof data.version !== 'string' ||
                typeof data.canWrite !== 'boolean' || typeof data.canEdit !== 'boolean' || typeof data.csrfToken !== 'string' ||
                (data.presenceScope != null && typeof data.presenceScope !== 'string') ||
                !Array.isArray(data.sheets) || !data.sheets.every(sheet =>
                    typeof sheet?.name === 'string' && Array.isArray(sheet.cells) && sheet.cells.every(cell =>
                        typeof cell?.address === 'string' && typeof cell.value === 'string' &&
                        (cell.formula === null || typeof cell.formula === 'string') && typeof cell.readOnly === 'boolean'))) {
                throw workbookError(status, 'The server did not return a workbook.');
            }
            return data;
        }

        /**
         * @param {WorkbookWriteRequest} [request]
         * @param {AbortSignal} [signal]
         */
        async #request(request, signal, endpoint = this.#endpoint) {
            let response;
            try {
                const headers = new Headers({ Accept: 'application/json' });
                let body;
                if (request) {
                    const { csrfToken, ...payload } = request;
                    headers.set('Content-Type', 'application/json');
                    headers.set('X-CellBridge-CSRF', csrfToken);
                    body = JSON.stringify(payload);
                }
                response = await fetch(endpoint, {
                    method: request ? 'POST' : 'GET',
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
                if (request) throw workbookError(response.status, endpoint === this.#endpoint
                    ? 'The workbook save request was redirected.' : 'The workbook preview request was redirected.');
                throw workbookError(401, signInMessage);
            }

            const data = await response.json().catch(() => null);
            if (!response.ok) {
                const fallback = response.status === 401 ? signInMessage
                    : response.status === 409 ? 'A newer workbook version is available.'
                    : response.status === 423 ? 'The workbook is locked. Try saving again shortly.'
                    : 'The server could not complete the workbook request.';
                const message = typeof data?.error === 'string' && data.error.trim() ? data.error : fallback;
                throw workbookError(response.status, message);
            }

            return { data, status: response.status };
        }
    };
})();
