import { bindVersions } from './editor-versions.js';

// Each editor registers its save and draft guards before its first read.
document.addEventListener('editorsession', ({ detail: { loadedVersion, beforeOpen } }) => {
    const button = document.getElementById('version-history');
    const endpoint = document.body.dataset.apiUrl;
    if (!button || !endpoint) return;
    const api = new URL(endpoint, location.href);
    if (api.origin !== location.origin || api.username || api.password) return;
    const preview = api.pathname.match(/\/versions\/(\d+)$/);
    const revision = preview?.[1] ?? null;
    button.hidden = false;

    let ready = !preview;
    if (preview) {
        api.pathname = api.pathname.slice(0, -preview[0].length);
        document.body.dataset.previewRevision = revision;
        const latest = new URL(location.href);
        for (const key of [...latest.searchParams.keys()]) {
            if (key.toLowerCase() === 'revision') latest.searchParams.delete(key);
        }
        latest.hash = '';
        const link = document.createElement('a');
        link.id = 'version-return';
        link.href = latest.href;
        link.title = 'Back to current version';
        link.setAttribute('aria-label', link.title);
        const caption = document.createElement('span');
        caption.textContent = 'Back to current';
        link.append(window.CellBridgeIcons.create('arrow'), caption);
        document.getElementById('save').after(link);
        document.addEventListener('editor-version-ready', () => {
            ready = true;
            const label = document.createElement('span');
            label.className = 'preview-version-label';
            label.textContent = 'Version ' + revision;
            label.title = label.textContent + ' · Read-only';
            const mode = document.createElement('span');
            mode.textContent = ' · Read-only';
            label.append(mode);
            document.getElementById('save-status').after(label);
        }, { once: true });
    }

    bindVersions({
        button, apiUrl: api.href, revision, beforeOpen, loadedVersion: () => ready && loadedVersion(),
        editor: document.body.dataset.editorApp
    });
}, { once: true });
