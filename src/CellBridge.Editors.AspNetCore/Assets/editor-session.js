(() => {
    'use strict';

    const autosaveDelay = 1500;
    const heartbeatInterval = 5000;
    const presenceTimeout = 10000;
    const maxPresenceBackoff = 60000;
    const reopenMessage = 'The file changed on the server. Copy any unsaved edits, then reopen the file.';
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
        const opener = referrer?.href === current.href ? null : referrer;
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

    function presenceView() {
        const details = document.querySelector('.editor-presence');
        const summary = details?.querySelector('summary');
        const avatars = details?.querySelector('.editor-presence-avatars');
        const list = details?.querySelector('ul');
        let shown = [];

        details?.addEventListener('keydown', event => {
            if (event.key !== 'Escape' || !details.open || event.defaultPrevented) return;
            event.preventDefault();
            event.stopPropagation();
            details.open = false;
            summary.focus();
        });

        return {
            show(names) {
                if (!details || (shown.length === names.length && names.every((name, i) => shown[i] === name))) return;
                shown = names;
                const circles = names.slice(0, 3).map(name => {
                    const words = name.split(/\s+/u);
                    const first = [...words[0]][0];
                    const last = words.length > 1 ? [...words.at(-1)][0] : '';
                    return (first + last).toLocaleUpperCase();
                });
                if (names.length > 3) circles.push('+' + (names.length - 3));
                avatars.replaceChildren(...circles.map(initials => {
                    const avatar = document.createElement('span');
                    avatar.textContent = initials;
                    return avatar;
                }));
                list.replaceChildren(...names.map(name => {
                    const item = document.createElement('li');
                    item.textContent = name;
                    return item;
                }));
                summary.setAttribute('aria-label', `Also here: ${names.length} ${names.length === 1 ? 'person' : 'people'}`);
                if (!names.length) details.open = false;
                details.hidden = !names.length;
            },
        };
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

    function startCollaboration({ snapshot, busy, load, install }, capture, writable, showSyncStatus, versionInstalled) {
        const { presenceScope } = snapshot() ?? {};
        if (!presenceScope) return;
        const apiUrl = document.body.dataset.apiUrl;
        const url = sameOriginUrl(apiUrl && apiUrl + '/presence');
        if (!url || !window.crypto?.randomUUID) return;

        const tabId = window.crypto.randomUUID();
        const view = presenceView();
        let timer;
        let pollController;
        let leaveRequest;
        let joined = false;
        let pageAway = false;
        let stopped = false;
        let reconnecting = false;
        let canWrite;
        let grantPending = false;
        let pending = '';
        let delay = heartbeatInterval;

        function active() {
            return !stopped && !pageAway && document.visibilityState !== 'hidden' && online();
        }

        function send(csrfToken, signal, leave = false) {
            return fetch(url.href, {
                method: 'POST', credentials: 'same-origin', mode: 'same-origin',
                cache: 'no-store', redirect: 'manual', signal, keepalive: leave,
                headers: {
                    Accept: 'application/json', 'Content-Type': 'application/json', 'X-CellBridge-CSRF': csrfToken,
                },
                body: JSON.stringify(leave ? { presenceScope, tabId, leave: true } : { presenceScope, tabId }),
            });
        }

        function pause() {
            window.clearTimeout(timer);
            pollController?.abort();
            view.show([]);
        }

        function stop(message) {
            stopped = true;
            writable(message);
            pause();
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
                leaveRequest = send(data.csrfToken, controller.signal, true);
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

        function wake() {
            if (!active() || pollController || leaveRequest) return;
            window.clearTimeout(timer);
            void poll();
        }

        async function poll() {
            const initial = current();
            if (!initial) return;
            const { csrfToken, version: initialVersion } = initial;
            const start = capture();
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
                const response = await send(csrfToken, signal);
                signal.throwIfAborted();
                const status = presenceStatus(response);
                if (!response.ok || status === 401) throw Object.assign(new Error('Presence request failed.'), { status });
                const peer = await response.json();
                signal.throwIfAborted();
                if (typeof peer?.version !== 'string' || !peer.version || typeof peer.canWrite !== 'boolean'
                    || !Array.isArray(peer.collaborators)) throw new Error('Invalid presence response.');

                const local = current();
                if (!local) return;
                const localVersion = local.version;
                const names = peer.collaborators.map(person => typeof person?.name === 'string' ? person.name.trim() : '')
                    .filter(Boolean);
                view.show(names);
                const previousGrant = canWrite;
                if (previousGrant !== undefined && previousGrant !== peer.canWrite) grantPending = true;
                canWrite = peer.canWrite;
                if (!reconnecting || !canWrite) writable(canWrite ? '' : readOnlyMessage);
                let versionPending = peer.version !== localVersion;
                const refreshGrant = typeof local.canWrite === 'boolean' ? local.canWrite !== canWrite
                    : grantPending || (!canWrite && (local.canEdit === true || local.canReview === true));
                pending = '';
                if (versionPending || refreshGrant) pending = refreshGrant && !canWrite ? readOnlyMessage : pendingMessage;

                const clean = capture();
                if (pending && clean.safe && !busy() && clean.revision === start.revision && localVersion === initialVersion) {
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
                        if (versionPending) versionInstalled();
                        versionPending = false;
                        grantPending = false;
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
            } catch (error) {
                if (signal.aborted && !timedOut) return;
                const failure = presenceFailure(error?.status);
                if (failure) stop(failure);
                else {
                    delay = Math.min(delay * 2, maxPresenceBackoff);
                    view.show([]);
                    showSyncStatus(pending || 'Shared updates are temporarily unavailable. Reconnecting…');
                }
            } finally {
                window.clearTimeout(timeout);
                pollController = undefined;
                if (active() && !leaveRequest) {
                    timer = window.setTimeout(wake, signal.aborted && !timedOut ? 0 : delay);
                }
            }
        }

        document.addEventListener('visibilitychange', () => {
            if (document.visibilityState === 'hidden') void leave();
            else wake();
        });
        window.addEventListener('pagehide', () => {
            pageAway = true;
            void leave();
        });
        window.addEventListener('pageshow', () => {
            if (!pageAway) return;
            pageAway = false;
            wake();
        });
        function disconnected() {
            if (stopped) return;
            reconnecting = true;
            writable(reconnectingMessage);
            pause();
            showSyncStatus(offlineMessage);
        }

        window.addEventListener('offline', disconnected);
        window.addEventListener('online', () => {
            if (reconnecting && !stopped) showSyncStatus(reconnectingMessage);
            wake();
        });
        if (online()) wake();
        else disconnected();
        return true;
    }

    window.CellBridgeSession = ({ dirty, save }) => {
        let revision = 0;
        let attemptedRevision = -1;
        let timer;
        let automaticDue = false;
        let composing = false;
        let inFlight;
        let flushing;
        let watchingUnload = false;
        let recoveryMessage = '';
        let writeBlock = '';
        let saveHold = { required: false };
        let syncMessage = '';
        let collaborationStarted = false;

        function createSaveIntent(explicit = false) {
            return Object.freeze({ hold: saveHold, explicit });
        }

        function saveUnavailable(intent, writing = true) {
            if (recoveryMessage) return recoveryMessage;
            if (writing && !online()) return offlineMessage;
            if (writing && writeBlock) return writeBlock;
            if ((intent && intent.hold !== saveHold) || (saveHold.required && !intent?.explicit)) return manualSaveMessage;
            return '';
        }

        function checkSavePermission(intent) {
            const unavailable = saveUnavailable(intent);
            if (unavailable) throw new SaveUnavailableError(unavailable);
        }

        function showSyncStatus(message = syncMessage) {
            syncMessage = message;
            const value = saveHold.required && online() && !writeBlock
                ? recoveryMessage || manualSaveMessage : syncMessage;
            const status = document.querySelector('.editor-sync-status');
            if (status && status.textContent !== value) status.textContent = value;
        }

        function clearManualSaveRequirement() {
            if (!saveHold.required) return;
            // Replace the identity so an intent created before the hold stays invalid.
            saveHold = { required: false };
            showSyncStatus();
        }

        function warnBeforeUnload(event) {
            if (!dirty() && !inFlight) return;
            event.preventDefault();
            event.returnValue = 'Unsaved changes';
        }

        function watchUnload(hasChanges) {
            const shouldWatch = hasChanges || Boolean(inFlight);
            if (watchingUnload === shouldWatch) return;
            watchingUnload = shouldWatch;
            if (shouldWatch) window.addEventListener('beforeunload', warnBeforeUnload);
            else window.removeEventListener('beforeunload', warnBeforeUnload);
        }

        function cancelAutomatic() {
            window.clearTimeout(timer);
            timer = undefined;
            automaticDue = false;
        }

        function scheduleAutomatic(hasChanges) {
            cancelAutomatic();
            if (hasChanges && !saveUnavailable() && !composing && !flushing && revision !== attemptedRevision) {
                timer = window.setTimeout(tryAutomatic, autosaveDelay);
            }
        }

        function changed() {
            revision++;
            const hasChanges = dirty();
            watchUnload(hasChanges);
            scheduleAutomatic(hasChanges);
        }

        function tryAutomatic() {
            cancelAutomatic();
            if (saveUnavailable() || composing || flushing || revision === attemptedRevision || !dirty()) return;
            if (inFlight) automaticDue = true;
            else void startSave(true, createSaveIntent());
        }

        async function invokeSave(automatic, intent, savingRevision) {
            let active = true;
            function checkAttemptPermission() {
                if (!active) throw new SaveUnavailableError('This save attempt has already finished.');
                checkSavePermission(intent);
            }
            const attempt = Object.freeze({
                checkSavePermission: checkAttemptPermission,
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
            const result = Promise.resolve().then(() => invokeSave(automatic, intent, savingRevision))
                .then(succeeded => {
                    inFlight = undefined;
                    const hasChanges = dirty();
                    // A void save can leave the editor dirty when a newer edit arrived during the request.
                    const completed = succeeded && (!hasChanges || revision !== savingRevision);
                    watchUnload(hasChanges);
                    if (!hasChanges) cancelAutomatic();
                    else if (automaticDue) tryAutomatic();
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
            if (!saveHold.required) return flush();
            // Let the click finish committing any active edit before checking for changes.
            await Promise.resolve();
            return !inFlight && !recoveryMessage && !dirty();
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
                }
                throw error;
            }
        }

        function collaborate(options) {
            if (collaborationStarted) return;
            collaborationStarted = startCollaboration(options,
                () => ({ revision, safe: !dirty() && !inFlight && !flushing && !composing && !recoveryMessage }),
                (message, { resumeAutomatic = false, requireManualSave = false } = {}) => {
                    writeBlock = message;
                    if (requireManualSave) saveHold = { required: true };
                    if (message || saveHold.required) cancelAutomatic();
                    else if (resumeAutomatic) scheduleAutomatic(dirty());
                }, showSyncStatus, clearManualSaveRequirement);
        }

        function showOfflineStatus(disconnected) {
            if (collaborationStarted) return;
            showSyncStatus(disconnected ? offlineMessage : '');
        }

        window.addEventListener('offline', () => {
            cancelAutomatic();
            showOfflineStatus(true);
        });
        window.addEventListener('online', () => {
            showOfflineStatus(false);
            if (!collaborationStarted) scheduleAutomatic(dirty());
        });
        if (!online()) showOfflineStatus(true);
        document.addEventListener('compositionstart', () => {
            composing = true;
            cancelAutomatic();
        }, true);
        document.addEventListener('compositionend', () => {
            composing = false;
            scheduleAutomatic(dirty());
        }, true);
        document.addEventListener('visibilitychange', () => {
            if (document.visibilityState === 'hidden') tryAutomatic();
        });
        watchUnload(dirty());
        bindBack(dirty, flushForBack);
        return {
            changed, flush, post, collaborate,
            isSaveUnavailable: error => error instanceof SaveUnavailableError,
            get recoveryMessage() { return recoveryMessage; },
        };
    };
})();
