import { createRoster } from './editor-cursors.js';

// Only a signed-in, CSRF-checked HTTP request can join or renew a tab.
// Each live snapshot or heartbeat follows a fresh document access check.
export function createPresence({ url, presenceScope, tabId, snapshot, presence, live, fallback }) {
    const roster = createRoster(presence, () => snapshot()?.version);
    let socket;
    let watchdog;
    let latest;
    let lastSync;
    let retryAfter = 0;
    let backoff = 5000;
    let lastSent;
    let sendTimer;
    let frame;
    let stopObserving;
    let listeners;

    function location() {
        const revision = snapshot();
        if (!presence || revision?.presenceScope !== presenceScope) return {};
        let current;
        try {
            current = presence.read();
        } catch {
            // A selection may cross a DOM node replaced during pagination or redraw.
            // Discard the cursor without interrupting version and access checks.
        }
        return { version: revision.version, location: current ?? null };
    }

    function publish() {
        sendTimer = undefined;
        if (!latest || roster.empty || socket.readyState !== WebSocket.OPEN) return;
        const position = location();
        if (!position.version) return;
        const message = JSON.stringify(position);
        if (message === lastSent) return;
        // When the network is slow, send only the latest position once it drains.
        if (socket.bufferedAmount > 4096) {
            sendTimer = window.setTimeout(publish, 150);
            return;
        }
        try {
            socket.send(message);
            lastSent = message;
        } catch { failed(); }
    }

    function changed() {
        if (roster.empty) return;
        if (latest && !sendTimer) sendTimer = window.setTimeout(publish, 80);
        if (!frame) {
            frame = window.requestAnimationFrame(() => {
                frame = undefined;
                roster.paint();
            });
        }
    }

    function show(peer) {
        roster.show(peer);
        if (roster.empty) {
            listeners?.abort();
            stopObserving?.();
            window.clearTimeout(sendTimer);
            if (frame) window.cancelAnimationFrame(frame);
            listeners = stopObserving = sendTimer = frame = lastSent = undefined;
        } else if (presence && !listeners) {
            listeners = new AbortController();
            const options = { capture: true, passive: true, signal: listeners.signal };
            for (const type of ['selectionchange', 'pointerup', 'keyup', 'input', 'focusin', 'scroll']) {
                document.addEventListener(type, changed, options);
            }
            window.addEventListener('resize', changed, options);
            window.visualViewport?.addEventListener('resize', changed, options);
            stopObserving = presence.observe?.(changed);
        }
    }

    function disconnect(retry) {
        window.clearTimeout(watchdog);
        const old = socket;
        socket = latest = undefined;
        old?.close();
        retryAfter = retry ? Date.now() + backoff : 0;
        backoff = retry ? Math.min(60000, backoff * 2) : 5000;
    }

    function failed() {
        disconnect(true);
        show({ collaborators: [] });
        fallback();
    }

    function connect() {
        if (socket || !presence || !window.WebSocket || Date.now() < retryAfter) return;
        const endpoint = new URL(url);
        endpoint.protocol = url.protocol === 'https:' ? 'wss:' : 'ws:';
        endpoint.pathname += '/live';
        try {
            socket = new WebSocket(endpoint.href);
        } catch {
            disconnect(true);
            return;
        }
        const current = socket;
        watchdog = window.setTimeout(failed, 5000);
        current.onopen = () => {
            if (current !== socket) return;
            try { current.send(JSON.stringify({ presenceScope, tabId })); } catch { failed(); }
        };
        current.onerror = current.onclose = () => {
            if (current === socket) failed();
        };
        current.onmessage = event => {
            if (current !== socket) return;
            let update;
            try { update = JSON.parse(event.data); } catch { failed(); return; }
            const pulse = update?.heartbeat === true && latest && Object.keys(update).length === 1;
            if (!pulse && (!update?.version || typeof update.version !== 'string'
                || typeof update.canWrite !== 'boolean' || !Array.isArray(update.collaborators))) {
                failed();
                return;
            }
            window.clearTimeout(watchdog);
            watchdog = window.setTimeout(failed, 8000);
            backoff = 5000;
            const changedState = !pulse && (latest?.version !== update.version || latest.canWrite !== update.canWrite);
            if (!pulse) {
                latest = update;
                show(update);
            }
            // Retry deferred loads even when cursor traffic replaces idle heartbeats.
            if (pulse || changedState || Date.now() - lastSync >= 4000) {
                lastSync = Date.now();
                live(latest);
            }
            if (!roster.empty && !lastSent && !sendTimer) publish();
        };
    }

    return {
        get connected() { return Boolean(socket); },
        location,
        heartbeat(peer) {
            show(peer);
            if (peer.live) connect();
        },
        changed,
        failed,
        pause() {
            disconnect(false);
            show({ collaborators: [] });
        },
    };
}
