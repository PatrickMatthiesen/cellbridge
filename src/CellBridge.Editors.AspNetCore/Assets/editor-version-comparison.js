import { compareVersionModels, comparisonScope, ComparisonLimitError } from './editor-version-diff.js';

const maxModelBytes = 8 * 1024 * 1024;
const maxExcerpt = 600;

async function readModel(endpoint, revision, options) {
    const response = await fetch(endpoint + '/' + revision, options);
    if (!response.ok) throw response;
    if (Number(response.headers.get('Content-Length')) > maxModelBytes) {
        await response.body?.cancel();
        throw new ComparisonLimitError();
    }

    // Compressed packages can produce much larger JSON. Bound the decoded
    // response before calling JSON.parse even if the server sent no length.
    const reader = response.body.getReader();
    const decoder = new TextDecoder('utf-8', { fatal: true });
    const chunks = [];
    let bytes = 0;
    try {
        while (true) {
            const { done, value } = await reader.read();
            if (done) break;
            options.signal.throwIfAborted();
            bytes += value.byteLength;
            if (bytes > maxModelBytes) {
                await reader.cancel();
                throw new ComparisonLimitError();
            }
            chunks.push(decoder.decode(value, { stream: true }));
        }
        options.signal.throwIfAborted();
    } finally {
        reader.releaseLock();
    }
    chunks.push(decoder.decode());
    const model = JSON.parse(chunks.join(''));
    if (typeof model?.version !== 'string' || !model.version) throw new Error('Missing saved version.');
    return model;
}

function failure(error, revision) {
    switch (error?.status) {
        case 401: return 'Sign in again to compare saved versions.';
        case 403: return 'You no longer have permission to compare these versions.';
        case 404:
        case 410: return revision ? 'Version ' + revision + ' is no longer available.' : 'Version history is no longer available.';
        case 413: return 'Version ' + revision + ' is too large for the browser editor.';
        case 415:
        case 422:
        case 501: return 'Version ' + revision + ' cannot be projected by the browser editor.';
    }
    if (error instanceof ComparisonLimitError) {
        return revision ? 'Version ' + revision + ' exceeds the comparison size limit.'
            : 'These versions contain too many records to compare here.';
    }
    if (!navigator.onLine) return 'You are offline. Reconnect and try again.';
    return 'Could not compare the selected saved versions. Try again.';
}

function changeBounds(before, after) {
    let start = 0;
    let suffix = 0;
    const length = Math.min(before.length, after.length);
    while (start < length && before[start] === after[start]) start++;
    // Keep surrogate pairs together when the strings differ in just the low surrogate.
    if (start > 0 && /[\uD800-\uDBFF]/.test(before[start - 1])) start--;
    while (suffix < length - start && before[before.length - 1 - suffix] === after[after.length - 1 - suffix]) suffix++;
    if (suffix > 0 && /[\uDC00-\uDFFF]/.test(before[before.length - suffix])) suffix--;
    return [start, suffix];
}

function appendExcerpt(node, value, start, end, tag, element) {
    if (!value) {
        node.textContent = '(empty)';
        return;
    }
    let first = Math.max(0, start - 60);
    let last = Math.min(value.length, first + maxExcerpt);
    if (first > 0 && /[\uDC00-\uDFFF]/.test(value[first])) first--;
    if (last < value.length && /[\uDC00-\uDFFF]/.test(value[last])) last--;
    if (first) node.append('…');
    if (tag && end > start) {
        node.append(value.slice(first, Math.min(start, last)));
        node.append(element(tag, '', value.slice(start, Math.min(end, last))));
        node.append(value.slice(Math.min(end, last), last));
    } else {
        node.append(value.slice(first, last));
    }
    if (last < value.length) node.append('…');
}

function renderChange(change, element) {
    const entry = element('li', 'change');
    entry.append(element('h4', '', change.kind + ' · ' + change.label));
    const sides = element('dl', 'change-sides');
    const oldText = typeof change.before === 'string' ? change.before : null;
    const newText = typeof change.after === 'string' ? change.after : null;
    const [start, suffix] = oldText !== null && newText !== null ? changeBounds(oldText, newText) : [0, 0];
    for (const [label, value, tag] of [['Before', change.before, 'del'], ['After', change.after, 'ins']]) {
        const side = element('div');
        const data = element('dd');
        side.append(element('dt', '', label), data);
        if (typeof value === 'string') {
            const content = element('bdi', 'excerpt');
            appendExcerpt(content, value, start, value.length - suffix, tag, element);
            data.append(content);
        } else if (value) {
            const cell = element('dl', 'cell');
            for (const [label, field] of [['Value', value.value], ['Formula', value.formula], ['Type', value.type]]) {
                if (field == null && label !== 'Value') continue;
                const content = element('bdi', 'excerpt');
                appendExcerpt(content, field, 0, 0, null, element);
                const item = element('dd');
                item.append(content);
                cell.append(element('dt', '', label), item);
            }
            data.append(cell);
        } else {
            data.textContent = 'Not present';
        }
        sides.append(side);
    }
    entry.append(sides);
    return entry;
}

export function createVersionComparison({ editor, endpoint, options, getPage, invalidate, isBlocked, action, element }) {
    const node = element('section', 'comparison');
    node.hidden = true;
    if (!Object.hasOwn(comparisonScope, editor)) return { node, addPage() {}, reset() {}, clear() {}, sync() {} };

    const toggle = action('compare-toggle', 'Compare versions', () => {
        if (isBlocked()) return;
        form.hidden = !form.hidden;
        toggle.setAttribute('aria-expanded', String(!form.hidden));
        if (form.hidden) clear();
        else before.focus();
    });
    const form = element('form', 'compare-form');
    form.id = 'editor-versions-compare';
    form.hidden = true;
    toggle.setAttribute('aria-controls', form.id);
    toggle.setAttribute('aria-expanded', 'false');
    const selectors = element('div', 'compare-selectors');
    const before = element('select');
    const after = element('select');
    for (const [caption, control] of [['Before', before], ['After', after]]) {
        const label = element('label', '', caption);
        label.append(control);
        selectors.append(label);
        control.addEventListener('change', () => {
            clear();
            if (before.value === after.value) status.textContent = 'Choose two different saved versions.';
        });
    }
    const controls = element('div', 'compare-controls');
    const submit = element('button', 'compare-submit', 'Compare saved versions');
    submit.type = 'submit';
    const cancel = action('compare-cancel', 'Cancel comparison', () => {
        clear();
        submit.focus();
        status.textContent = 'Comparison canceled.';
    });
    cancel.hidden = true;
    controls.append(submit, cancel);
    const status = element('p', 'compare-status');
    status.setAttribute('role', 'status');
    const results = element('div', 'compare-results');
    const paginationHelp = element('p', 'compare-help', 'Use Show older versions to add choices.');
    paginationHelp.hidden = true;
    const scope = element('p', 'compare-help', comparisonScope[editor]);
    form.append(selectors, paginationHelp, controls, scope, status, results);
    node.append(toggle, form);
    form.addEventListener('submit', compare);

    const seen = new Set();
    let history;
    let pending;

    function sync() {
        const blocked = isBlocked();
        toggle.disabled = blocked;
        before.disabled = after.disabled = blocked;
        submit.setAttribute('aria-disabled', String(blocked || Boolean(pending) || before.value === after.value));
    }

    function clear() {
        pending?.abort();
        pending = null;
        cancel.hidden = true;
        status.textContent = '';
        results.replaceChildren();
        sync();
    }

    function reset() {
        clear();
        node.hidden = form.hidden = true;
        toggle.setAttribute('aria-expanded', 'false');
        history = null;
        seen.clear();
        before.replaceChildren();
        after.replaceChildren();
    }

    function addPage(page, previewRevision) {
        const firstPage = !history;
        history ??= page;
        const { currentRevision } = history;
        const selected = [before.value, after.value];
        for (const revision of [currentRevision, ...page.items.map(item => item.revision)]) {
            if (seen.has(revision)) continue;
            seen.add(revision);
            const label = revision === currentRevision ? 'Current saved version (' + revision + ')' : 'Version ' + revision;
            for (const select of [before, after]) {
                const option = element('option', '', label);
                option.value = revision;
                select.append(option);
            }
        }
        if (firstPage || selected[0] === selected[1]) {
            before.value = previewRevision && previewRevision !== currentRevision && seen.has(previewRevision) ? previewRevision
                : [...seen].find(revision => revision !== currentRevision) ?? currentRevision;
            after.value = currentRevision;
        }
        paginationHelp.hidden = !Number.isSafeInteger(page.nextOffset);
        node.hidden = seen.size < 2;
        sync();
    }

    function showResults(result, revisions) {
        if (!result.count) {
            status.textContent = 'No differences found in the content available to this comparison.';
            return;
        }
        const count = result.count === 1 ? '1 difference' : result.count + ' differences';
        status.textContent = result.count === result.changes.length ? count + '.'
            : 'Showing the first ' + result.changes.length + ' of ' + count + '.';
        results.append(element('h3', '', 'Version ' + revisions[0] + ' → ' + revisions[1]));
        if (result.approximate) {
            results.append(element('p', 'compare-help', 'Large text blocks were matched by position, so insertions can appear as changes.'));
        }
        const list = element('ul', 'changes');
        for (const change of result.changes) list.append(renderChange(change, element));
        results.append(list);
    }

    async function compare(event) {
        event.preventDefault();
        const revisions = [before.value, after.value];
        if (isBlocked() || pending || node.hidden || form.hidden || revisions[0] === revisions[1] ||
            !revisions.every(revision => seen.has(revision))) return;
        clear();
        const controller = pending = new AbortController();
        const request = { ...options, signal: controller.signal };
        const selectedHistory = history;
        cancel.hidden = false;
        status.textContent = 'Loading saved versions…';
        sync();
        try {
            const models = await Promise.all(revisions.map(async revision => {
                try {
                    return await readModel(endpoint, revision, request);
                } catch (error) {
                    throw { error, revision };
                }
            }));
            if (pending !== controller) return;
            // Check access again after both immutable reads. If either side
            // was picked as current, it must still be the head from this list.
            const page = await getPage(0, controller.signal);
            if (pending !== controller) return;
            const currentIndex = revisions.indexOf(selectedHistory.currentRevision);
            if (currentIndex >= 0 && (page.currentRevision !== selectedHistory.currentRevision ||
                page.version !== selectedHistory.version || models[currentIndex].version !== selectedHistory.version)) {
                invalidate();
                return;
            }
            showResults(compareVersionModels(editor, ...models), revisions);
        } catch (caught) {
            if (pending !== controller) return;
            const { error = caught, revision } = caught;
            controller.abort();
            const code = error?.status;
            if (code === 409 || code === 412) invalidate();
            else if (code === 401 || code === 403 || (!revision && (code === 404 || code === 410))) {
                invalidate(failure(error, revision));
            } else {
                status.textContent = failure(error, revision);
            }
        } finally {
            if (pending === controller) {
                pending = null;
                if (document.activeElement === cancel) submit.focus();
                cancel.hidden = true;
                sync();
            }
        }
    }

    return { node, addPage, reset, clear, sync };
}
