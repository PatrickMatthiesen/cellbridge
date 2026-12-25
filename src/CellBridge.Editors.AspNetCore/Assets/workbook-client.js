'use strict';

(() => {
    const signInMessage = 'Sign in again from the library to open or save this workbook.';
    const resultTypes = new Set(['number', 'text', 'boolean', 'error', 'blank', 'date']);
    const invalidWorkbook = 'The server did not return a workbook.';
    // Keep these bounds in sync with BrowserWorkbook.
    const maxRows = 10_000;
    const maxColumns = 128;
    const maxGridRecords = 100_000;
    const maxPhysicalGridCells = 250_000;

    /** @param {number} status @param {string} message */
    function workbookError(status, message) {
        return Object.assign(new Error(message), { status });
    }

    function expandBlankRuns(sheets, status) {
        const recordCount = sheets.reduce((count, sheet) => count + sheet.cells.length, 0);
        if (recordCount > maxGridRecords) throw workbookError(status, invalidWorkbook);
        let remainingCells = maxPhysicalGridCells - recordCount;
        for (const sheet of sheets) {
            let expanded;
            for (let index = 0; index < sheet.cells.length; index++) {
                const cell = sheet.cells[index];
                if (cell.repeat === undefined) {
                    expanded?.push(cell);
                    continue;
                }

                const { repeat, ...blank } = cell;
                const match = /^([A-Z]{1,2})([1-9][0-9]{0,4})$/.exec(blank.address);
                if (!match || match[0] !== blank.address || Number(match[2]) > maxRows ||
                    !Number.isInteger(repeat) || repeat < 2 || repeat > maxColumns ||
                    blank.value !== '' || blank.rawType !== 'blank' || blank.formula !== null ||
                    blank.calculated !== false || blank.resultType != null) {
                    throw workbookError(status, invalidWorkbook);
                }
                let column = 0;
                for (const letter of match[1]) column = column * 26 + letter.charCodeAt(0) - 64;
                const endColumn = column + repeat - 1;
                remainingCells -= repeat - 1;
                if (endColumn > maxColumns || remainingCells < 0) throw workbookError(status, invalidWorkbook);

                expanded ??= sheet.cells.slice(0, index);
                expanded.push(blank);
                for (column++; column <= endColumn; column++) {
                    const prefix = column > 26 ? String.fromCharCode(64 + Math.floor((column - 1) / 26)) : '';
                    const letter = String.fromCharCode(65 + (column - 1) % 26);
                    expanded.push({ ...blank, address: prefix + letter + match[2] });
                }
            }
            if (expanded) sheet.cells = expanded;
        }
    }

    function validChartSource(source) {
        return source == null || typeof source.sheet === 'string' && typeof source.range === 'string';
    }

    function validPreviewChart(chart) {
        return chart?.start && chart.end && ['line', 'bar', 'column', 'pie'].includes(chart.kind) &&
            (chart.id == null || typeof chart.id === 'string' && chart.id.length > 0) &&
            validChartSource(chart.categorySource) &&
            (chart.title == null || typeof chart.title === 'string') &&
            Array.isArray(chart.labels) && chart.labels.every(label => typeof label === 'string') &&
            Array.isArray(chart.series) && chart.series.every(series =>
                typeof series?.name === 'string' && validChartSource(series.source) && Array.isArray(series.values) &&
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

        /** @param {string} version @param {readonly WorkbookChange[]} changes @param {string} csrfToken @param {string} [history]
         * @param {readonly WorkbookDimension[]} [dimensions] */
        async save(version, changes, csrfToken, history, dimensions) {
            return this.#viewRequest({ version, changes, csrfToken, history, dimensions });
        }

        /** @param {string} version @param {WorkbookEdit} edit @param {string} csrfToken @param {string} [history] */
        async saveEdit(version, edit, csrfToken, history) {
            return this.#viewRequest({ version, edit, csrfToken, history });
        }

        /** @param {string} version @param {string} restore @param {string} csrfToken @param {string} history */
        async restore(version, restore, csrfToken, history) {
            return this.#viewRequest({ version, restore, csrfToken, history });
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
            const { data, status } = await this.#request({ version, changes, csrfToken,
                isolateInvalidFormulas: changes.some(change => change.formula) || undefined }, signal, endpoint.href);
            if (typeof data?.version !== 'string' || !Array.isArray(data.sheets) || !data.sheets.every(sheet =>
                typeof sheet?.name === 'string' && Array.isArray(sheet.cells) && sheet.cells.every(cell =>
                    typeof cell?.address === 'string' && typeof cell.value === 'string' &&
                    resultTypes.has(cell.resultType)) &&
                (sheet.invalidFormulas == null || Array.isArray(sheet.invalidFormulas) &&
                    sheet.invalidFormulas.every(address => typeof address === 'string' && /^[A-Z]{1,2}[1-9]\d{0,4}$/.test(address))) &&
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
                throw workbookError(status, invalidWorkbook);
            }
            expandBlankRuns(data.sheets, status);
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
                const error = workbookError(response.status, message);
                if (response.status === 422 && typeof data?.sheet === 'string' && typeof data?.address === 'string')
                    Object.assign(error, { sheet: data.sheet, address: data.address });
                throw error;
            }

            return { data, status: response.status };
        }
    };
})();
