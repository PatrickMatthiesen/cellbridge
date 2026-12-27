import { createVersionComparison } from './editor-version-comparison.js';

const timestamp = new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'medium' });
const isRevision = value => typeof value === 'string' && /^\d+$/.test(value);
const changed = 'The current version changed. Reload history to review the latest version.';

function element(tag, name, text) {
    const node = document.createElement(tag);
    if (name) node.className = 'editor-versions-' + name;
    if (text) node.textContent = text;
    return node;
}

function action(name, label, run) {
    const control = element('button', name, label);
    control.type = 'button';
    control.addEventListener('click', run);
    return control;
}

function navigate(revision) {
    const url = new URL(window.location.href);
    url.hash = '';
    for (const key of [...url.searchParams.keys()]) {
        if (key.toLowerCase() === 'revision') url.searchParams.delete(key);
    }
    if (revision !== null) url.searchParams.set('revision', revision);
    window.location.assign(url.href);
}

function failure(error, restoring = false) {
    switch (error?.status) {
        case 400: return 'This request could not be verified. Reload history and try again.';
        case 401: return 'Sign in again to use version history.';
        case 403: return restoring ? 'You do not have permission to restore this version.'
            : 'You do not have permission to view version history.';
        case 404:
        case 410: return restoring ? 'This version is no longer available.' : 'Version history is unavailable for this file.';
        case 413: return 'This version is too large for the browser editor.';
        case 405:
        case 415:
        case 422:
        case 501: return restoring ? 'This file does not support restoring versions.' : 'This file does not support version history.';
        case 409:
        case 412: return changed;
        case 423: return 'This file is locked. Try again when it is unlocked.';
    }
    if (!navigator.onLine) return 'You are offline. Reconnect and reload history.';
    if (restoring) return 'Could not confirm the restore. Check your connection and reload history before trying again.';
    return error instanceof TypeError ? 'Could not reach the server. Check your connection and try again.'
        : 'Could not load version history. Try again.';
}

export function bindVersions({ button, apiUrl, revision, beforeOpen, loadedVersion, editor }) {
    const icon = window.CellBridgeIcons.create;
    const endpoint = apiUrl.replace(/\/$/, '') + '/versions';
    const options = { credentials: 'same-origin', redirect: 'error', cache: 'no-store' };
    const panel = element('aside');
    panel.id = 'editor-versions';
    panel.hidden = true;
    panel.setAttribute('aria-label', 'Version history');
    button.setAttribute('aria-controls', panel.id);
    button.setAttribute('aria-expanded', 'false');

    const header = element('div', 'header');
    const dismiss = action('close', '', () => close());
    dismiss.setAttribute('aria-label', 'Close version history');
    dismiss.append(icon('close'));
    header.append(icon('history'), element('h2', '', 'Version history'), dismiss);

    const scroll = element('div', 'scroll');
    const status = element('div', 'status');
    status.setAttribute('role', 'status');
    const retry = action('retry', 'Reload history', () => load(0));
    const list = element('ol', 'list');
    const more = action('more', 'Show older versions', () => load(nextOffset));
    const preview = element('div', 'preview');
    preview.hidden = revision === null;
    const latest = action('latest', 'Return to latest', () => openVersion(null));
    latest.prepend(icon('back'));
    const restore = action('restore', 'Restore this version', () => {
        if (!canRestore() || reading || opening) return;
        restore.hidden = true;
        confirmation.hidden = false;
        cancel.focus();
    });
    const confirmation = element('div', 'confirmation');
    const cancel = action('cancel', 'Cancel', () => {
        confirmation.hidden = true;
        updateRestore();
        restore.focus();
    });
    const confirm = action('restore', 'Confirm restore', restoreVersion);
    const explanation = element('p', '', 'Restoring this version creates a new current version.');
    explanation.id = 'editor-versions-explanation';
    confirm.setAttribute('aria-describedby', explanation.id);
    confirmation.append(explanation, cancel, confirm);
    const previewTitle = element('strong');
    preview.append(latest, previewTitle, restore, confirmation);
    const comparison = createVersionComparison({
        editor, endpoint, options, getPage, invalidate, isBlocked: () => Boolean(opening || restoring), action, element
    });
    scroll.append(status, retry, preview, comparison.node, list, more);
    panel.append(header, scroll);
    document.body.append(panel);

    let snapshot;
    let nextOffset;
    let reading;
    let opening;
    let restoring = false;

    function canRestore() {
        return isRevision(revision) && snapshot?.canRestore === true && snapshot.csrfToken &&
            revision !== snapshot.currentRevision && loadedVersion();
    }

    function updateRestore() {
        if (revision !== null) previewTitle.textContent = (loadedVersion() ? 'Previewing version ' : 'Version ') + revision;
        restore.hidden = restoring || !confirmation.hidden || !canRestore();
        restore.disabled = Boolean(reading || opening || restoring);
    }

    function message(text, reload = false) {
        status.textContent = text;
        retry.hidden = !reload;
        if (reload) scroll.scrollTop = 0;
    }

    function invalidate(text = changed) {
        const restoreFocus = comparison.node.contains(document.activeElement);
        snapshot = null;
        comparison.reset();
        confirmation.hidden = more.hidden = true;
        list.replaceChildren();
        updateRestore();
        message(text, true);
        if (restoreFocus) retry.focus();
    }

    function row(item) {
        const current = item.revision === snapshot.currentRevision;
        const selected = revision === null ? current : item.revision === revision;
        const entry = element('li');
        const target = current ? null : item.revision;
        const line = selected ? element('div', 'row') : action('row', '', () => openVersion(target));
        line.title = 'Version ' + item.revision;
        if (selected) line.setAttribute('aria-current', 'true');
        const date = element('time', '', timestamp.format(new Date(item.modifiedUtc)));
        date.dateTime = item.modifiedUtc;
        const details = element('span', 'details');
        const author = element('bdi', '', item.author || 'Unknown author');
        author.title = author.textContent;
        const byline = element('span', 'byline');
        byline.append(element('span', '', 'Version ' + item.revision + ' ·'), author);
        details.append(date, byline);
        line.append(details);
        if (current || selected) line.append(element('span', 'badge', current ? 'Current' : 'Preview'));
        if (!selected) line.append(icon('chevron-right'));
        entry.append(line);
        return entry;
    }

    async function getPage(offset, signal) {
        const response = await fetch(endpoint + '?offset=' + offset, { ...options, signal });
        if (!response.ok) throw response;
        const page = await response.json();
        if (!isRevision(page.currentRevision) || !page.version || !Array.isArray(page.items) ||
            !page.items.every(item => isRevision(item?.revision))) throw new Error();
        return page;
    }

    async function load(offset) {
        if (reading || opening || restoring) return;
        const controller = reading = new AbortController();
        confirmation.hidden = true;
        more.setAttribute('aria-disabled', 'true');
        if (offset) more.textContent = 'Loading older versions…';
        if (!offset) {
            snapshot = null;
            comparison.reset();
            more.hidden = true;
            list.replaceChildren();
            scroll.scrollTop = 0;
        }
        updateRestore();
        message(offset ? '' : 'Loading version history…');
        try {
            const page = await getPage(offset, controller.signal);
            if (controller.signal.aborted) return;
            // Offset pagination is only valid while the head of the history stays the same.
            if (offset && (snapshot.currentRevision !== page.currentRevision || snapshot.version !== page.version)) {
                invalidate(changed);
                return;
            }
            if (!offset) snapshot = page;
            else if (!page.canRestore) snapshot.canRestore = false;
            const entries = page.items.map(row);
            list.append(...entries);
            comparison.addPage(page, revision);
            if (offset && document.activeElement === more) {
                entries.map(entry => entry.querySelector('button')).find(Boolean)?.focus();
            }
            nextOffset = page.nextOffset;
            more.hidden = !Number.isSafeInteger(nextOffset) || nextOffset <= offset;
            message(list.childElementCount ? '' : 'No versions are available.');
        } catch (error) {
            if (!controller.signal.aborted) invalidate(failure(error));
        } finally {
            if (reading === controller) {
                reading = null;
                more.removeAttribute('aria-disabled');
                more.textContent = 'Show older versions';
                updateRestore();
            }
        }
    }

    async function openVersion(target) {
        if (opening || restoring) return;
        const controller = opening = new AbortController();
        comparison.clear();
        confirmation.hidden = true;
        updateRestore();
        let ready;
        try {
            ready = await beforeOpen();
        } catch {
            ready = false;
        }
        if (controller.signal.aborted) return;
        if (ready) {
            navigate(target);
            return;
        }
        opening = null;
        comparison.sync();
        updateRestore();
        message(revision !== null && !loadedVersion()
            ? 'The preview is not ready. Use Back to current to return to the latest version.'
            : 'Finish any pending edits and save your changes before opening another version.', !snapshot);
        scroll.scrollTop = 0;
    }

    async function restoreVersion() {
        if (panel.hidden || confirmation.hidden || restoring || opening || reading || !canRestore()) return;
        restoring = true;
        comparison.clear();
        const { version, currentRevision, csrfToken } = snapshot;
        confirmation.hidden = more.hidden = true;
        restore.hidden = true;
        latest.disabled = true;
        message('Restoring version…');
        try {
            const response = await fetch(endpoint + '/' + revision + '/restore', {
                ...options, method: 'POST',
                headers: { 'Content-Type': 'application/json', 'X-CellBridge-CSRF': csrfToken },
                body: JSON.stringify({ version, currentRevision, sourceVersion: loadedVersion() })
            });
            if (!response.ok) throw response;
            const result = await response.json();
            if (!isRevision(result.revision) || !result.version) throw new Error();
            navigate(null);
        } catch (error) {
            restoring = latest.disabled = false;
            invalidate(failure(error, true));
        }
    }

    const chrome = document.querySelectorAll('.masthead, .editor-sync-banner, .editor-toolbar, .editor-chrome');
    const footer = document.querySelector('#word-status-bar, .slide-status, .workbook-footer');
    function position() {
        if (panel.hidden) return;
        const top = Math.max(0, ...Array.from(chrome, node => node.getBoundingClientRect().bottom));
        const status = footer?.getBoundingClientRect();
        panel.style.top = top + 'px';
        panel.style.bottom = (status?.height ? Math.max(0, window.innerHeight - status.top) : 0) + 'px';
    }

    function show() {
        panel.hidden = false;
        button.setAttribute('aria-expanded', 'true');
        position();
        dismiss.focus({ preventScroll: true });
        if (!restoring) load(0);
    }

    function close(restoreFocus = true) {
        reading?.abort();
        opening?.abort();
        reading = opening = null;
        comparison.reset();
        panel.hidden = true;
        button.setAttribute('aria-expanded', 'false');
        // The File menu closes before the pane opens. Focus its visible trigger
        // or the corresponding command on the current ribbon tab.
        if (restoreFocus) (window.CellBridgeRibbon?.anchor(button) ?? button).focus({ preventScroll: true });
    }

    if (window.ResizeObserver) {
        const observer = new ResizeObserver(position);
        for (const node of chrome) observer.observe(node);
        if (footer) observer.observe(footer);
    }
    window.addEventListener('resize', position);
    button.addEventListener('click', () => panel.hidden ? show() : close());
    // On a phone the workspace is completely covered. Reveal it before a
    // command tries to focus a field or the editor behind the pane.
    document.addEventListener('click', event => {
        if (panel.hidden || panel.contains(event.target) || event.target.closest('[aria-controls="editor-versions"]')) return;
        if (panel.offsetWidth === window.innerWidth && event.target.closest('button, input, select, a')) close(false);
    }, true);
    // At intermediate widths a keyboard user can return to an existing
    // inspector. Keep the newly focused control in view, with its draft intact.
    document.addEventListener('focusin', event => {
        if (panel.hidden || !event.target.closest('main') || event.target.closest('dialog')) return;
        const target = event.target.getBoundingClientRect();
        const pane = panel.getBoundingClientRect();
        if (target.left >= pane.left && target.bottom > pane.top && target.top < pane.bottom) close(false);
    });
    document.addEventListener('editor-version-ready', updateRestore);
    panel.addEventListener('keyup', event => event.stopPropagation());
    window.addEventListener('keydown', event => {
        if (panel.hidden) return;
        const inside = event.composedPath().includes(panel);
        const escape = event.key === 'Escape' && !event.isComposing && !event.defaultPrevented;
        // Let the editor handle Escape in its own controls and drafts.
        if (!inside && !(escape && [button, document, document.body].includes(event.target))) return;
        event.stopImmediatePropagation();
        if (escape) {
            event.preventDefault();
            close();
        }
    }, true);
    window.addEventListener('pageshow', event => {
        if (!event.persisted) return;
        restoring = latest.disabled = false;
        opening = null;
        if (!panel.hidden) load(0);
    });
    window.addEventListener('pagehide', () => comparison.reset());
    if (revision !== null) show();
}
