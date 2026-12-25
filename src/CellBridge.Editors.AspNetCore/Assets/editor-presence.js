import { createRoster } from './editor-cursors.js';

// Only the signed-in, CSRF-checked HTTP heartbeat can join or renew a tab.
// The socket carries transient coordinates. It never grants access or installs content.
export function createPresence({ url, presenceScope, tabId, snapshot, presence, wake }) {
    const roster = createRoster(presence, () => snapshot()?.version);
    let socket;
    let handshake;
    let ready = false;
    let sequence = 0;
    let retryAfter = 0;
    let backoff = 5000;
    let lastSent;
    let sendTimer;
    let frame;
    let refreshRequested;
    let stopObserving;
    const listeners = new AbortController();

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
        if (!ready || roster.empty || socket.readyState !== WebSocket.OPEN) return;
        const position = location();
        if (!position.version) return;
        const message = JSON.stringify(position);
        if (message === lastSent) return;
        // When the network is slow, send only the latest position once it drains.
        if (socket.bufferedAmount > 4096) {
            sendTimer = window.setTimeout(publish, 150);
            return;
        }
        socket.send(message);
        lastSent = message;
    }

    function changed() {
        if (roster.empty) return;
        if (ready && !sendTimer) sendTimer = window.setTimeout(publish, 80);
        if (!frame) {
            frame = window.requestAnimationFrame(() => {
                frame = undefined;
                roster.paint();
            });
        }
    }

    function disconnect(retry) {
        window.clearTimeout(handshake);
        window.clearTimeout(sendTimer);
        sendTimer = lastSent = undefined;
        ready = false;
        const old = socket;
        socket = undefined;
        old?.close();
        retryAfter = retry ? Date.now() + backoff : 0;
        backoff = retry ? Math.min(60000, backoff * 2) : 5000;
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
        handshake = window.setTimeout(() => disconnect(true), 8000);
        current.onopen = () => {
            if (current === socket) current.send(JSON.stringify({ presenceScope, tabId }));
        };
        current.onclose = () => {
            if (current === socket) disconnect(true);
        };
        current.onmessage = event => {
            if (current !== socket) return;
            let update;
            try { update = JSON.parse(event.data); } catch { disconnect(true); return; }
            if (!update?.version || typeof update.version !== 'string' || !Array.isArray(update.collaborators)) {
                disconnect(true);
                return;
            }
            if (!ready) {
                window.clearTimeout(handshake);
                ready = true;
                backoff = 5000;
            }
            sequence++;
            const alone = roster.empty;
            roster.show(update);
            if (roster.empty) lastSent = undefined;
            else if (alone || !lastSent) publish();
            if (update.version !== snapshot()?.version && update.version !== refreshRequested) {
                // Ask the normal save-aware path to check the revision, once per change.
                refreshRequested = update.version;
                wake();
            }
        };
    }

    if (presence) {
        const options = { capture: true, passive: true, signal: listeners.signal };
        for (const type of ['selectionchange', 'pointerup', 'keyup', 'input', 'focusin', 'scroll']) {
            document.addEventListener(type, changed, options);
        }
        window.addEventListener('resize', changed, options);
        window.visualViewport?.addEventListener('resize', changed, options);
        stopObserving = presence.observe?.(changed);
    }

    return {
        get sequence() { return sequence; },
        location: () => ready && !roster.empty ? {} : location(),
        heartbeat(peer, sentAt) {
            // A live update can arrive while a heartbeat is in flight.
            if (!ready || sequence === sentAt) {
                roster.show(peer);
                if (roster.empty) lastSent = undefined;
            }
            if (peer.live) connect();
            else if (socket) disconnect(false);
            changed();
        },
        changed,
        stop() {
            listeners.abort();
            stopObserving?.();
        },
        pause() {
            disconnect(false);
            roster.show({ collaborators: [] });
            if (frame) window.cancelAnimationFrame(frame);
            frame = refreshRequested = undefined;
        },
    };
}
