import { createPresence } from './editor-presence.js';
import { startDraftRecovery } from './editor-drafts.js';

(() => {
    'use strict';

    const autosaveDelay = 1500;
    const heartbeatInterval = 5000;
    const leaseInterval = 10000;
    const presenceTimeout = 10000;
    const maxPresenceBackoff = 60000;
    const reopenMessage = 'This editing session changed on the server. Review and copy any local changes before reopening the file.';
    const signInMessage = 'Your sign-in expired. Copy any unsaved edits, then sign in and reopen the file.';
    const readOnlyMessage = 'Editing access changed. Copy any unsaved edits before reopening the file.';
    const pendingMessage = 'An update is pending. Finish editing to see the latest version.';
    const offlineMessage = 'You are offline. Reconnect before saving.';
    const reconnectingMessage = 'Checking access before saving.';
    const manualSaveMessage = 'The file changed while you were offline. Use Save to reconcile your edits.';

    class SaveUnavailableError extends Error {}

    function online() {
        return window.navigator.onLine !== false;
    }

    function sameOriginUrl(value) {
        if (!value) return null;
        try {
            const url = new URL(value, document.baseURI);
            return ['http:', 'https:'].includes(url.protocol) && url.origin === window.location.origin
                && !url.username && !url.password ? url : null;
        } catch {
            return null;
        }
    }

    function bindBack(dirty, flush) {
        const link = document.querySelector('a.library-link');
        if (!link) return;

        const current = new URL(window.location.href);
        const hasReturnUrl = [...current.searchParams.keys()].some(key => key.toLowerCase() === 'returnurl');
        const referrer = hasReturnUrl ? null : sameOriginUrl(document.referrer);
        // Never bounce the library link between a document and its version previews.
        const opener = referrer?.pathname === current.pathname ? null : referrer;
        const destination = opener ?? sameOriginUrl(link.getAttribute('href'));
        if (!destination) {
            link.removeAttribute('href');
            return;
        }
        if (opener) link.href = opener.href;

        let leaving = false;
        link.addEventListener('click', async event => {
            if (event.defaultPrevented || event.button !== 0 || event.altKey || event.ctrlKey
                || event.metaKey || event.shiftKey || (link.target && link.target.toLowerCase() !== '_self')
                || link.hasAttribute('download')) return;

            event.preventDefault();
            if (leaving) return;
            leaving = true;
            try {
                do {
                    if (!await flush()) return;
                } while (dirty());
                const navigation = window.navigation;
                const currentIndex = navigation?.currentEntry?.index;
                const previous = currentIndex > 0
                    ? navigation.entries().find(entry => entry.index === currentIndex - 1)
                    : null;
                const previousUrl = sameOriginUrl(previous?.url);
                if (previousUrl && opener && !opener.hash) previousUrl.hash = '';
                if (previousUrl?.href === destination.href) {
                    // History traversal restores the previous page's scroll and form state.
                    await navigation.traverseTo(previous.key).committed.catch(() => window.location.assign(destination.href));
                } else {
                    window.location.assign(destination.href);
                }
            } finally {
                leaving = false;
            }
        });
    }

    function presenceFailure(status) {
        if (status === 401 || (status >= 300 && status < 400)) return signInMessage;
        if (status === 403 || status === 404 || status === 410) {
            return 'Access to this file ended. Copy any unsaved edits, then sign in or request access before reopening the file.';
        }
        if (status === 400) return 'This tab could not verify access. Copy any unsaved edits, then reopen the file.';
        return status === 409 ? reopenMessage : '';
    }

    function presenceStatus(response) {
        return response.redirected || response.type === 'opaqueredirect' ? 401 : response.status;
    }

    function startCollaboration({ snapshot, busy, load, install, onPeerChange, presence }, capture, writable, showSyncStatus, versionInstalled) {
        const { presenceScope } = snapshot() ?? {};
        if (!presenceScope) return;
        const apiUrl = document.body.dataset.apiUrl;
        const url = sameOriginUrl(apiUrl && apiUrl + '/presence');
        if (!url || !window.crypto?.randomUUID) return;

        const tabId = window.crypto.randomUUID();
        const view = createPresence({ url, presenceScope, tabId, snapshot, presence, live, fallback });
        const listeners = new AbortController();
        const options = { signal: listeners.signal };
        let timer;
        let pollController;
        let renewing;
        let loading;
        let leaveRequest;
        let joined = false;
        let pageAway = false;
        let stopped = false;
        let reconnecting = false;
        let canWrite;
        let grantPending = false;
        let pending = '';
        let pendingVersion;
        let delay = heartbeatInterval;

        function active() {
            return !stopped && !pageAway && document.visibilityState !== 'hidden' && online();
        }

        function send(csrfToken, signal, { leave, renew } = {}) {
            return fetch(url.href, {
                method: 'POST', credentials: 'same-origin', mode: 'same-origin',
                cache: 'no-store', redirect: 'manual', signal, keepalive: Boolean(leave),
                headers: {
                    Accept: 'application/json', 'Content-Type': 'application/json', 'X-CellBridge-CSRF': csrfToken,
                },
                body: JSON.stringify(leave || renew ? { presenceScope, tabId, leave, renew }
                    : { presenceScope, tabId, ...view.location() }),
            });
        }

        function cancelSchedule() {
            window.clearTimeout(timer);
            renewing?.abort();
            renewing = undefined;
        }

        function cancel() {
            cancelSchedule();
            pollController?.abort();
            pollController = loading = undefined;
        }

        function pause() {
            cancel();
            view.pause();
        }

        function stop(message) {
            stopped = true;
            writable(message);
            pause();
            listeners.abort();
            showSyncStatus(message);
        }

        function current() {
            const data = snapshot();
            if (data?.presenceScope === presenceScope) return data;
            stop(reopenMessage);
            return null;
        }

        async function leave() {
            pause();
            if (!joined || stopped) return;
            joined = false;
            if (!online()) return;
            const data = current();
            if (!data) return;

            const controller = new AbortController();
            const timeout = window.setTimeout(() => controller.abort(), presenceTimeout);
            try {
                leaveRequest = send(data.csrfToken, controller.signal, { leave: true });
                const response = await leaveRequest;
                controller.signal.throwIfAborted();
                const failure = presenceFailure(presenceStatus(response));
                if (failure) stop(failure);
            } catch {
                // A tab that cannot send its leave expires on the server.
            } finally {
                window.clearTimeout(timeout);
                leaveRequest = undefined;
                wake();
            }
        }

        // Keep the 20-second tab lease tied to current sign-in and CSRF credentials.
        // This exchange does not fetch document metadata or drive synchronization.
        async function renew() {
            if (!active() || !view.connected) return;
            const data = current();
            if (!data) return;
            const controller = renewing = new AbortController();
            const timeout = window.setTimeout(() => controller.abort(), heartbeatInterval);
            try {
                const response = await send(data.csrfToken, controller.signal, { renew: true });
                controller.signal.throwIfAborted();
                const status = presenceStatus(response);
                // A missing lease can rejoin. A full HTTP check distinguishes
                // an expired tab from a changed document generation.
                const failure = status === 409 ? '' : presenceFailure(status);
                if (status === 204) timer = window.setTimeout(renew, leaseInterval);
                else if (failure) stop(failure);
                else view.failed();
            } catch {
                if (controller === renewing) view.failed();
            } finally {
                window.clearTimeout(timeout);
                if (controller === renewing) renewing = undefined;
            }
        }

        function fallback() {
            cancel();
            if (active()) timer = window.setTimeout(wake, 0);
        }

        function live(peer) {
            if (!active() || (loading?.version === peer.version && loading.canWrite === peer.canWrite)) return;
            // A newer version or permission must invalidate a slower content load.
            pollController?.abort();
            void synchronize(peer);
        }

        function wake() {
            if (!active() || pollController || leaveRequest || view.connected) return;
            window.clearTimeout(timer);
            void synchronize();
        }

        async function synchronize(update) {
            const initial = current();
            if (!initial) return;
            const { csrfToken, version: initialVersion } = initial;
            const start = capture();
            loading = update;
            const controller = new AbortController();
            const { signal } = controller;
            pollController = controller;
            let timedOut = false;
            const timeout = window.setTimeout(() => {
                timedOut = true;
                controller.abort();
            }, presenceTimeout);

            try {
                joined = true;
                let peer = update;
                if (!peer) {
                    const response = await send(csrfToken, signal);
                    signal.throwIfAborted();
                    const status = presenceStatus(response);
                    if (!response.ok || status === 401) throw Object.assign(new Error('Presence request failed.'), { status });
                    peer = await response.json();
                    signal.throwIfAborted();
                    if (typeof peer?.version !== 'string' || !peer.version || typeof peer.canWrite !== 'boolean'
                        || !Array.isArray(peer.collaborators)) throw new Error('Invalid presence response.');
                }

                const local = current();
                if (!local) return;
                const localVersion = local.version;
                const previousGrant = canWrite;
                if (previousGrant !== undefined && previousGrant !== peer.canWrite) grantPending = true;
                canWrite = peer.canWrite;
                if (!reconnecting || !canWrite) writable(canWrite ? '' : readOnlyMessage);
                let versionPending = peer.version !== localVersion;
                const refreshGrant = typeof local.canWrite === 'boolean' ? local.canWrite !== canWrite
                    : grantPending || (!canWrite && (local.canEdit === true || local.canReview === true));
                onPeerChange?.(versionPending || refreshGrant);
                pendingVersion = versionPending && !refreshGrant ? peer.version : undefined;
                pending = '';
                if (versionPending || refreshGrant) pending = refreshGrant && !canWrite ? readOnlyMessage : pendingMessage;

                const clean = capture();
                if (pending && clean.safe && !busy() && clean.revision === start.revision && localVersion === initialVersion) {
                    if (canWrite ? previousGrant === false : refreshGrant) showSyncStatus(pending);
                    const fresh = await load(signal);
                    signal.throwIfAborted();
                    if (fresh?.presenceScope !== presenceScope) {
                        stop(reopenMessage);
                        return;
                    }
                    const latest = current();
                    if (!latest) return;
                    const after = capture();
                    if (latest.version === localVersion && after.safe && !busy() && after.revision === clean.revision
                        && fresh.version === peer.version) {
                        install(fresh);
                        view.changed();
                        if (versionPending) versionInstalled();
                        versionPending = false;
                        grantPending = false;
                        pendingVersion = undefined;
                        pending = '';
                    }
                }
                if (reconnecting) {
                    reconnecting = false;
                    writable(canWrite ? '' : readOnlyMessage, {
                        resumeAutomatic: canWrite && previousGrant !== false && !versionPending && !refreshGrant,
                        requireManualSave: versionPending,
                    });
                }
                showSyncStatus(pending);
                delay = heartbeatInterval;
                if (!update) view.heartbeat(peer);
            } catch (error) {
                if (controller !== pollController || signal.aborted && !timedOut) return;
                const failure = presenceFailure(error?.status);
                if (failure) stop(failure);
                else {
                    delay = Math.min(delay * 2, maxPresenceBackoff);
                    cancelSchedule();
                    view.pause();
                    showSyncStatus(pending || 'Shared updates are temporarily unavailable. Reconnecting…');
                }
            } finally {
                window.clearTimeout(timeout);
                if (controller === pollController) {
                    pollController = loading = undefined;
                    if (active() && !leaveRequest) {
                        if (!view.connected) timer = window.setTimeout(wake, delay);
                        else if (!update) timer = window.setTimeout(renew, leaseInterval);
                    }
                }
            }
        }

        document.addEventListener('visibilitychange', () => {
            if (document.visibilityState === 'hidden') void leave();
            else wake();
        }, options);
        window.addEventListener('pagehide', () => {
            pageAway = true;
            void leave();
        }, options);
        window.addEventListener('pageshow', () => {
            if (!pageAway) return;
            pageAway = false;
            wake();
        }, options);
        function disconnected() {
            if (stopped) return;
            reconnecting = true;
            writable(reconnectingMessage);
            pause();
            showSyncStatus(offlineMessage);
        }

        window.addEventListener('offline', disconnected, options);
        window.addEventListener('online', () => {
            if (reconnecting && !stopped) showSyncStatus(reconnectingMessage);
            wake();
        }, options);
        if (online()) wake();
        else disconnected();
        return {
            changed: view.changed,
            get pendingVersion() { return pendingVersion; },
            saved(knownVersion) {
                // A successful merge consumes the old hint. Preserve newer hints
                // and permission changes that arrived while the save was in flight.
                if (!knownVersion || pendingVersion !== knownVersion || stopped || reconnecting) return;
                pendingVersion = undefined;
                pending = '';
                onPeerChange?.(false);
                showSyncStatus('');
            },
        };
    }

    const panels = new WeakMap();

    function positionPanel(dialog, anchor, side, avoid) {
        const viewport = window.visualViewport;
        const margin = 8;
        const gap = 5;
        const left = (viewport?.offsetLeft ?? 0) + margin;
        const top = (viewport?.offsetTop ?? 0) + margin;
        const width = Math.max(0, (viewport?.width ?? (document.documentElement.clientWidth || window.innerWidth)) - 2 * margin);
        const height = Math.max(0, (viewport?.height ?? (document.documentElement.clientHeight || window.innerHeight)) - 2 * margin);
        dialog.style.maxWidth = `${width}px`;
        const rect = anchor.getBoundingClientRect();
        const panelWidth = dialog.getBoundingClientRect().width;
        const after = rect.right + gap;
        const before = rect.left - gap - panelWidth;
        const fitsRight = after + panelWidth <= left + width;
        const beside = side === 'right' && (fitsRight || before >= left);
        const below = top + height - rect.bottom - gap;
        const above = rect.top - gap - top;
        // Keep the trigger visible unless that would leave too little room for the form.
        const space = Math.max(above, below);
        dialog.style.maxHeight = `${beside || space < 140 ? height : Math.min(space, height)}px`;
        const panelHeight = dialog.getBoundingClientRect().height;
        let x = rect.left;
        let y = rect.top;
        if (beside) {
            x = fitsRight ? after : before;
        } else {
            const flip = panelHeight > below && above > below;
            y = flip ? rect.top - gap - panelHeight : rect.bottom + gap;
        }
        x = Math.max(left, Math.min(x, left + width - panelWidth));
        y = Math.max(top, Math.min(y, top + height - panelHeight));
        // A toolbar can be directly above the cells or artwork being edited.
        // Move only as far as needed to expose the selection and keep the trigger usable.
        const area = avoid?.();
        const overlaps = (r, a, b) => a < r.right && a + panelWidth > r.left && b < r.bottom && b + panelHeight > r.top;
        if (area && overlaps(area, x, y)) {
            const positions = [[area.right + gap, y], [area.left - gap - panelWidth, y],
                [x, area.bottom + gap], [x, area.top - gap - panelHeight]];
            const distance = ([a, b]) => Math.abs(x - a) + Math.abs(y - b);
            const nearest = positions.filter(([a, b]) => a >= left && a + panelWidth <= left + width &&
                b >= top && b + panelHeight <= top + height && !overlaps(rect, a, b))
                .sort((a, b) => distance(a) - distance(b))[0];
            if (nearest) [x, y] = nearest;
        }
        dialog.style.left = `${x}px`;
        dialog.style.top = `${y}px`;
    }

    function openPanel(dialog, anchor, { side = 'bottom', keepOpen, avoid } = {}) {
        panels.get(dialog)?.dispose();
        const listeners = new AbortController();
        const { signal } = listeners;
        const observer = window.ResizeObserver && new ResizeObserver(position);
        const { left, top, maxWidth, maxHeight } = dialog.style;
        const state = { dispose, redirected: false };
        panels.set(dialog, state);

        function position(event) {
            if (event?.type === 'scroll' && event.composedPath().includes(dialog)) return;
            if (dialog.open && !signal.aborted) positionPanel(dialog, anchor, side, avoid);
        }

        function dispose() {
            if (signal.aborted) return;
            listeners.abort();
            observer?.disconnect?.();
            dialog.removeAttribute('data-editor-panel');
            Object.assign(dialog.style, { left, top, maxWidth, maxHeight });
            if (!dialog.style.length) dialog.removeAttribute('style');
            // Later close listeners still need to know whether focus moved outside.
            if (state.redirected) window.setTimeout(() => {
                if (panels.get(dialog) === state) panels.delete(dialog);
            }, 0);
            else panels.delete(dialog);
        }

        function dismiss(event) {
            const escape = event.type === 'keydown';
            if (escape && (event.key !== 'Escape' || event.defaultPrevented || event.isComposing)) return;
            if (!dialog.open) {
                // Native close is queued. A user can already have moved to another
                // field by the time the editor tries to restore its original focus.
                if (event.type === 'focusin' && !dialog.contains(event.target)) state.redirected = true;
                return;
            }
            if (document.querySelector('dialog[open]:not([data-editor-panel])')) return;
            if (!escape && (event.composedPath().includes(dialog) || keepOpen?.())) return;
            if (escape) event.preventDefault();
            state.redirected = !escape;
            const allowed = dialog.dispatchEvent(new Event('cancel', { cancelable: true }));
            if (signal.aborted || !dialog.open) return;
            if (allowed) dialog.close();
            else state.redirected = false;
        }

        // Setting open directly leaves selection and focus in place until the editor focuses its field.
        dialog.dataset.editorPanel = '';
        dialog.open = true;
        dialog.close ??= function (value) {
            if (!this.open) return;
            if (value !== undefined) this.returnValue = value;
            this.open = false;
            this.dispatchEvent(new Event('close'));
        };
        dialog.addEventListener('close', () => {
            if (dialog.open) return; // A queued close can arrive after reopening.
            dispose();
        }, { signal });
        document.addEventListener('keydown', dismiss, { signal });
        for (const type of ['pointerdown', 'click', 'focusin']) {
            document.addEventListener(type, dismiss, { capture: true, signal });
        }
        window.addEventListener('scroll', position, { capture: true, passive: true, signal });
        window.addEventListener('resize', position, { signal });
        window.visualViewport?.addEventListener('resize', position, { signal });
        window.visualViewport?.addEventListener('scroll', position, { signal });
        observer?.observe(dialog);
        if (anchor instanceof Element) observer?.observe(anchor);
        position();
    }

    window.CellBridgePanel = {
        open: openPanel,
        redirected: dialog => panels.get(dialog)?.redirected === true,
    };

    function recoveryView(status, report) {
        if (!status || !report) return null;

        const banner = document.createElement('div');
        banner.className = 'editor-sync-banner';
        status.before(banner);
        const actions = document.createElement('div');
        actions.className = 'editor-recovery-action';
        actions.hidden = true;
        const reopen = document.createElement('a');
        reopen.className = 'editor-reopen';
        reopen.href = window.location.href;
        reopen.target = '_blank';
        reopen.rel = 'noopener';
        reopen.textContent = 'Reopen in a new tab';
        reopen.hidden = true;
        const dialog = document.createElement('dialog');
        dialog.className = 'editor-recovery';
        dialog.id = 'editor-recovery';
        dialog.setAttribute('aria-labelledby', 'editor-recovery-title');
        dialog.setAttribute('aria-describedby', 'editor-recovery-description');
        dialog.innerHTML = `
            <h2 id="editor-recovery-title" tabindex="-1" autofocus>Review local edits</h2>
            <p id="editor-recovery-description"></p>
            <div class="editor-recovery-comparison">
                <label>Local edits<textarea readonly rows="10" spellcheck="false"></textarea></label>
                <label><span></span><textarea readonly rows="10" spellcheck="false"></textarea></label>
            </div>
            <div class="editor-recovery-buttons">
                <button type="button" data-copy><span>Copy<span class="editor-recovery-label-suffix"> local edits</span></span></button>
                <button type="button" data-download><span>Download<span class="editor-recovery-label-suffix"> local edits</span></span></button>
                <form method="dialog"><button>Close</button></form>
            </div>
            <p role="status"></p>`;
        const [local, comparison] = dialog.querySelectorAll('textarea');
        const feedback = dialog.querySelector('[role="status"]');
        const copy = dialog.querySelector('[data-copy]');
        const download = dialog.querySelector('[data-download]');
        let opening = 0;
        let modalAction;

        function addAction(container) {
            const button = document.createElement('button');
            button.type = 'button';
            button.textContent = 'Review local edits';
            button.setAttribute('aria-haspopup', 'dialog');
            button.setAttribute('aria-controls', dialog.id);
            button.addEventListener('click', () => {
                const content = report();
                dialog.querySelector('#editor-recovery-description').textContent = content.description ??
                    'Copy or download your local edits as text. Keep original images separately.';
                local.value = content.local;
                comparison.value = content.comparison;
                comparison.parentElement.hidden = !content.comparison;
                comparison.previousElementSibling.textContent = content.latest
                    ? 'Latest saved state from the conflict check' : 'Original saved state';
                copy.disabled = download.disabled = !local.value;
                feedback.textContent = local.value ? '' : 'There are no local edits to export.';
                opening++;
                dialog.showModal();
                dialog.scrollTop = 0;
            });
            container.append(button);
            return button;
        }

        addAction(actions);
        banner.append(status, actions, reopen);
        document.body.append(dialog);
        // Keep editor shortcuts out of the comparison, including the save shortcut.
        dialog.addEventListener('keydown', event => event.stopPropagation());
        dialog.addEventListener('close', () => {
            if (!dialog.open) local.value = comparison.value = feedback.textContent = '';
        });
        copy.addEventListener('click', async () => {
            const copyOpening = opening;
            try {
                await navigator.clipboard.writeText(local.value);
            } catch {
                if (!dialog.open || copyOpening !== opening) return;
                local.focus();
                local.select();
                feedback.textContent = 'Clipboard access is unavailable. Copy the selected text manually.';
                return;
            }
            if (dialog.open && copyOpening === opening) feedback.textContent = 'Local edits copied.';
        });
        download.addEventListener('click', () => {
            const url = URL.createObjectURL(new Blob([local.value], { type: 'text/plain;charset=utf-8' }));
            const link = document.createElement('a');
            link.href = url;
            link.download = 'cellbridge-local-edits.txt';
            link.click();
            window.setTimeout(() => URL.revokeObjectURL(url), 30000);
        });
        return (visible, modal, sessionChanged) => {
            actions.hidden = !visible;
            reopen.hidden = !sessionChanged;
            if (modalAction && (!visible || !modalAction.closest('dialog')?.open || (modal && !modal.contains(modalAction)))) {
                modalAction.remove();
                modalAction = undefined;
            }
            if (visible && modal?.open && !modalAction) {
                const button = modalAction = addAction(modal);
                modal.addEventListener('close', () => {
                    button.remove();
                    if (modalAction === button) modalAction = undefined;
                }, { once: true });
            }
        };
    }

    function bindDownload(version, flush, report) {
        const button = document.getElementById('download-copy');
        const url = sameOriginUrl(document.body.dataset.apiUrl);
        if (!button || !url) return;
        url.pathname += '/download';
        button.addEventListener('click', async () => {
            if (button.hasAttribute('aria-busy')) return;
            button.setAttribute('aria-busy', 'true');
            report();
            try {
                if (!version()) return report('Finish the current edit before downloading a copy.');
                if (!await flush()) return report('Save your changes before downloading a copy.');
                const current = version();
                if (!current) return report('Finish the current edit before downloading a copy.');
                url.searchParams.set('version', current);
                const name = document.querySelector('.editor-heading h1').textContent;
                const response = await fetch(url.href, { cache: 'no-store', credentials: 'same-origin', redirect: 'error' });
                if (response.status === 409) return report('The file has changed. Reopen it before downloading a copy.');
                if (!response.ok || !response.headers.get('Content-Disposition')?.startsWith('attachment')) {
                    return report('Could not download this file. Check your access and try again.');
                }
                const link = document.createElement('a');
                link.download = name;
                link.href = URL.createObjectURL(await response.blob());
                link.click();
                window.setTimeout(() => URL.revokeObjectURL(link.href), 30000);
            } catch {
                report('Could not download this file. Check your connection and try again.');
            } finally {
                button.removeAttribute('aria-busy');
            }
        });
    }

    window.CellBridgeSession = ({ dirty, save, recovery, downloadVersion }) => {
        let revision = 0;
        let attemptedRevision = -1;
        let timer;
        let automaticDue = false;
        let automaticReady;
        let composing = false;
        let inFlight;
        let flushing;
        let watchingUnload = false;
        let draftDirty = false;
        let fileMessage;
        let fileMessageTimer;
        let recoveryMessage = '';
        let writeBlock = '';
        let lastSaveBlock = '';
        let attentionTimer;
        let saveHold = { required: false };
        let syncMessage = '';
        let collaboration;
        let storedDrafts;
        let restoringDraft = false;
        let recoveryNeeded = false;
        const status = document.querySelector('.editor-sync-status');
        const showRecovery = recoveryView(status, recovery);

        function reportFileAction(text) {
            window.clearTimeout(fileMessageTimer);
            fileMessage?.remove();
            if (!text) return;
            fileMessage = document.createElement('p');
            fileMessage.className = 'editor-file-status';
            fileMessage.setAttribute('role', 'status');
            document.querySelector('.masthead').after(fileMessage);
            fileMessage.textContent = text;
            fileMessageTimer = window.setTimeout(() => fileMessage.remove(), 8000);
        }

        function updateRecovery(modal) {
            const block = saveBlock();
            showRecovery?.(Boolean(recoveryMessage || recoveryNeeded ||
                dirty() && (block || saveHold.required)), modal, block === reopenMessage);
        }

        function setRecoveryNeeded(needed, modal) {
            recoveryNeeded = needed;
            updateRecovery(modal);
        }

        function createSaveIntent(explicit = false) {
            return Object.freeze({ hold: saveHold, explicit });
        }

        function saveBlock() {
            // Going offline cannot clear a terminal access or session failure.
            if (!online() && (!writeBlock || writeBlock === reconnectingMessage)) return offlineMessage;
            return writeBlock;
        }

        function saveUnavailable(intent, writing = true) {
            if (restoringDraft) return 'Draft recovery is saving.';
            if (recoveryMessage) return recoveryMessage;
            const block = writing && saveBlock();
            if (block) return block;
            if ((intent && intent.hold !== saveHold) || (saveHold.required && !intent?.explicit)) return manualSaveMessage;
            return '';
        }

        function checkSavePermission(intent) {
            const unavailable = saveUnavailable(intent);
            if (unavailable) throw new SaveUnavailableError(unavailable);
        }

        function showSyncStatus(message = syncMessage, attempted = false) {
            syncMessage = message;
            const block = saveBlock();
            // A clean view already refreshed to read-only needs no recovery warning.
            const warn = Boolean(block && (block !== readOnlyMessage || message === readOnlyMessage || dirty()));
            const value = warn ? 'Saving is blocked. ' + block :
                saveHold.required && !block ? recoveryMessage || manualSaveMessage : message;
            if (status) {
                status.toggleAttribute('data-save-blocked', warn);
                if (status.textContent !== value || attempted) status.textContent = value;
                if (attempted && warn) {
                    status.setAttribute('data-save-attempt', '');
                    window.clearTimeout(attentionTimer);
                    attentionTimer = window.setTimeout(() => status.removeAttribute('data-save-attempt'), 1500);
                } else if (!warn) status.removeAttribute('data-save-attempt');
            }
            updateRecovery();
            if (lastSaveBlock !== block) {
                lastSaveBlock = block;
                document.dispatchEvent(new Event('editorsaveavailabilitychange'));
            }
        }

        function clearManualSaveRequirement() {
            if (!saveHold.required) return;
            // Replace the identity so an intent created before the hold stays invalid.
            saveHold = { required: false };
            showSyncStatus();
        }

        function warnBeforeUnload(event) {
            if (!draftDirty && !dirty() && !inFlight) return;
            event.preventDefault();
            event.returnValue = 'Unsaved changes';
        }

        function watchUnload(hasChanges) {
            const shouldWatch = draftDirty || hasChanges || Boolean(inFlight);
            if (watchingUnload === shouldWatch) return;
            watchingUnload = shouldWatch;
            if (shouldWatch) window.addEventListener('beforeunload', warnBeforeUnload);
            else window.removeEventListener('beforeunload', warnBeforeUnload);
        }

        function setDraftDirty(hasDraft) {
            if (draftDirty && !hasDraft) reportFileAction();
            draftDirty = Boolean(hasDraft);
            watchUnload(dirty());
        }

        function cancelAutomatic() {
            window.clearTimeout(timer);
            timer = undefined;
            automaticDue = false;
        }

        function canSaveAutomatically(hasChanges) {
            return hasChanges && !saveUnavailable() && !composing && !flushing && revision !== attemptedRevision &&
                (!automaticReady || automaticReady());
        }

        function scheduleAutomatic(hasChanges) {
            cancelAutomatic();
            if (canSaveAutomatically(hasChanges)) {
                timer = window.setTimeout(tryAutomatic, autosaveDelay);
            }
        }

        function resumeAutomatic() {
            if (automaticReady && !timer && !automaticDue) scheduleAutomatic(dirty());
        }

        function changed() {
            revision++;
            storedDrafts?.checkpoint();
            collaboration?.changed();
            const hasChanges = dirty();
            watchUnload(hasChanges);
            scheduleAutomatic(hasChanges);
            updateRecovery();
        }

        function tryAutomatic() {
            cancelAutomatic();
            if (!canSaveAutomatically(dirty())) return;
            if (inFlight) automaticDue = true;
            else {
                automaticReady = undefined;
                void startSave(true, createSaveIntent());
            }
        }

        async function invokeSave(automatic, intent, savingRevision) {
            let active = true;
            function checkAttemptPermission() {
                if (!active) throw new SaveUnavailableError('This save attempt has already finished.');
                checkSavePermission(intent);
            }
            const attempt = Object.freeze({
                checkSavePermission: checkAttemptPermission,
                deferAutomaticUntil(ready) {
                    if (!active || !automatic) return;
                    attemptedRevision = -1;
                    automaticReady = ready;
                },
                async post(send) {
                    checkAttemptPermission();
                    return sendSave(send);
                },
            });
            try {
                checkAttemptPermission();
                attemptedRevision = savingRevision;
                const result = save(automatic, attempt);
                // A synchronous callback ends before any microtasks it queued can run.
                if (typeof result?.then === 'function') return (await result) !== false;
                return result !== false;
            } catch {
                return false;
            } finally {
                active = false;
            }
        }

        function startSave(automatic, intent) {
            const savingRevision = revision;
            const knownVersion = collaboration?.pendingVersion;
            const result = Promise.resolve().then(() => invokeSave(automatic, intent, savingRevision))
                .then(succeeded => {
                    inFlight = undefined;
                    collaboration?.changed();
                    const hasChanges = dirty();
                    // A void save can leave the editor dirty when a newer edit arrived during the request.
                    const completed = succeeded && (!hasChanges || revision !== savingRevision);
                    watchUnload(hasChanges);
                    storedDrafts?.checkpoint(true);
                    if (!hasChanges) {
                        if (succeeded) collaboration?.saved(knownVersion);
                        automaticReady = undefined;
                        cancelAutomatic();
                    }
                    else if (automaticDue) tryAutomatic();
                    else resumeAutomatic();
                    updateRecovery();
                    return completed;
                });
            inFlight = { intent, result };
            watchUnload(true);
            return result;
        }

        async function flushPending(intent) {
            const pending = inFlight;
            if (pending && !await pending.result && pending.intent.hold === intent.hold) return false;
            if (saveUnavailable(intent, false)) return false;
            if (!dirty()) return true;

            do {
                if (saveUnavailable(intent) || !await startSave(false, intent)) return false;
            } while (dirty());

            if (saveUnavailable(intent, false)) return false;
            if (intent.explicit && intent.hold.required) clearManualSaveRequirement();
            return true;
        }

        function flush({ explicit = false } = {}) {
            const intent = createSaveIntent(explicit);
            if (saveBlock() && (explicit || !inFlight && dirty())) {
                showSyncStatus(syncMessage, true);
                return Promise.resolve(false);
            }
            if (saveUnavailable(intent, false)) return Promise.resolve(false);
            cancelAutomatic();
            if (flushing?.intent.hold === intent.hold) return flushing.result;

            const result = Promise.resolve(flushing?.result).then(() => flushPending(intent)).finally(() => {
                if (flushing?.intent === intent) {
                    flushing = undefined;
                    scheduleAutomatic(dirty());
                }
            });
            flushing = { intent, result };
            return result;
        }

        async function flushForBack() {
            // Let focus changes commit any active edit before checking for a panel draft.
            await Promise.resolve();
            if (!draftDirty) {
                if (saveHold.required) return !inFlight && !recoveryMessage && !dirty();
                if (!await flush()) return false;
                if (!draftDirty) return true;
            }
            reportFileAction('Apply or cancel the current edit before leaving.');
            return false;
        }

        async function post(send) {
            checkSavePermission();
            return sendSave(send);
        }

        async function sendSave(send) {
            try {
                return await send();
            } catch (error) {
                const status = error?.status;
                // A transport failure, timeout, redirect, or unusable success response can follow a committed write.
                const rejected = (status >= 400 && status < 500 && status !== 408) || status === 507;
                if (!rejected) {
                    recoveryMessage = 'The server may have saved your changes. Copy your edits, then reopen the file to check what was saved.';
                    cancelAutomatic();
                    if (saveHold.required) showSyncStatus();
                    else updateRecovery();
                }
                throw error;
            }
        }

        function collaborate(options) {
            if (collaboration) return;
            const draftUrl = sameOriginUrl(document.body.dataset.apiUrl && document.body.dataset.apiUrl.replace(/\/+$/, '') + '/draft-key');
            const draft = options.draft;
            if (draft && draftUrl && !storedDrafts && !document.body.dataset.previewRevision) {
                const initialScope = options.snapshot()?.draftScope;
                const clean = () => !draftDirty && !dirty() && !inFlight && !flushing && !composing && !options.busy();
                const ready = version => {
                    const data = options.snapshot();
                    return data?.draftScope === initialScope && data?.version === version && data.canEdit && data.canWrite &&
                        !saveBlock() && !recoveryMessage && clean() && (!draft.canRestore || draft.canRestore());
                };
                storedDrafts = startDraftRecovery({
                    endpoint: draftUrl.href, status, snapshot: options.snapshot,
                    capture: draft.capture, describe: draft.describe, busy: () => Boolean(inFlight || composing),
                    canRestore: version => !restoringDraft && ready(version),
                    async restore(changes, version, stillOpen) {
                        if (!ready(version) || restoringDraft || !stillOpen()) throw new SaveUnavailableError('The editor changed. Review the draft again.');
                        restoringDraft = true;
                        cancelAutomatic();
                        try {
                            const saved = await draft.replay(changes, {
                                post(send) {
                                    if (!ready(version) || !stillOpen()) throw new SaveUnavailableError('The editor changed. Review the draft again.');
                                    return sendSave(send);
                                },
                            });
                            if (ready(version) && saved.draftScope === initialScope) {
                                try {
                                    options.install(saved);
                                    clearManualSaveRequirement();
                                    collaboration?.saved();
                                    return 'Draft recovered and saved.';
                                } catch {
                                    // The save response already confirmed the write.
                                }
                            }
                            return 'Draft saved. Reopen the file to see the saved version.';
                        } finally {
                            restoringDraft = false;
                            scheduleAutomatic(dirty());
                        }
                    },
                });
            }
            collaboration = startCollaboration(options,
                () => ({ revision, safe: !draftDirty && !dirty() && !inFlight && !flushing && !composing && !recoveryMessage && !restoringDraft }),
                (message, { resumeAutomatic = false, requireManualSave = false } = {}) => {
                    writeBlock = message;
                    storedDrafts?.setAccessBlocked(Boolean(message && message !== reconnectingMessage));
                    if (requireManualSave) saveHold = { required: true };
                    if (message || saveHold.required) cancelAutomatic();
                    else if (resumeAutomatic) scheduleAutomatic(dirty());
                }, showSyncStatus, clearManualSaveRequirement);
        }

        function showOfflineStatus(disconnected) {
            if (collaboration) return;
            showSyncStatus(disconnected ? offlineMessage : '');
        }

        window.addEventListener('offline', () => {
            cancelAutomatic();
            showOfflineStatus(true);
        });
        window.addEventListener('online', () => {
            showOfflineStatus(false);
            if (!collaboration) scheduleAutomatic(dirty());
        });
        if (!online()) showOfflineStatus(true);
        document.addEventListener('compositionstart', () => {
            composing = true;
            cancelAutomatic();
        }, true);
        document.addEventListener('compositionend', () => {
            composing = false;
            storedDrafts?.checkpoint();
            scheduleAutomatic(dirty());
        }, true);
        document.addEventListener('visibilitychange', () => {
            if (document.visibilityState === 'hidden') tryAutomatic();
        });
        watchUnload(dirty());
        bindBack(dirty, flushForBack);
        if (downloadVersion) {
            const availableVersion = () => !composing && !draftDirty && downloadVersion();
            bindDownload(availableVersion, flush, reportFileAction);
            document.dispatchEvent(new CustomEvent('editorsession', { detail: {
                loadedVersion: downloadVersion,
                beforeOpen: async () => Boolean(availableVersion() && await flushForBack() &&
                    availableVersion() && !dirty() && !inFlight && !recoveryMessage),
            } }));
        }
        return {
            changed, flush, post, collaborate, setRecoveryNeeded, setDraftDirty, resumeAutomatic, reportFileAction,
            checkpointDraft: () => storedDrafts?.checkpoint(),
            get draftDirty() { return draftDirty; },
            isSaveUnavailable: error => error instanceof SaveUnavailableError,
            get saveBlock() { return saveBlock(); },
            get recoveryMessage() { return recoveryMessage; },
        };
    };
})();
