(() => {
    'use strict';

    const autosaveDelay = 1500;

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
            if (hasChanges && !recoveryMessage && !composing && !flushing && revision !== attemptedRevision) {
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
            if (recoveryMessage || composing || flushing || revision === attemptedRevision || !dirty()) return;
            if (inFlight) automaticDue = true;
            else void startSave(true);
        }

        function startSave(automatic) {
            const savingRevision = revision;
            attemptedRevision = savingRevision;
            inFlight = Promise.resolve().then(() => save(automatic)).then(result => result !== false, () => false)
                .then(succeeded => {
                    inFlight = undefined;
                    const hasChanges = dirty();
                    watchUnload(hasChanges);
                    if (!hasChanges) cancelAutomatic();
                    else if (automaticDue) tryAutomatic();
                    // A void save can leave the editor dirty when a newer edit arrived during the request.
                    return succeeded && (!hasChanges || revision !== savingRevision);
                });
            watchUnload(true);
            return inFlight;
        }

        async function flushPending() {
            if (inFlight && !await inFlight) return false;
            if (recoveryMessage) return false;
            while (dirty()) {
                if (!await startSave(false)) return false;
            }
            return true;
        }

        function flush() {
            cancelAutomatic();
            if (!flushing) {
                flushing = Promise.resolve().then(flushPending).finally(() => {
                    flushing = undefined;
                    scheduleAutomatic(dirty());
                });
            }
            return flushing;
        }

        async function post(send) {
            if (recoveryMessage) throw new Error(recoveryMessage);
            try {
                return await send();
            } catch (error) {
                const status = error?.status;
                // A transport failure, timeout, redirect, or unusable success response can follow a committed write.
                const rejected = (status >= 400 && status < 500 && status !== 408) || status === 507;
                if (!rejected) {
                    recoveryMessage = 'The server may have saved your changes. Copy your edits, then reopen the file to check what was saved.';
                    cancelAutomatic();
                }
                throw error;
            }
        }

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
        bindBack(dirty, flush);
        return { changed, flush, post, get recoveryMessage() { return recoveryMessage; } };
    };
})();
