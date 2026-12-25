import { bindVersions } from './editor-versions.js';

// Each editor registers its save and draft guards before its first read.
document.addEventListener('editorsession', ({ detail: { loadedVersion, beforeOpen } }) => {
    const masthead = document.querySelector('.masthead');
    const endpoint = document.body.dataset.apiUrl;
    if (!masthead || !endpoint) return;
    const api = new URL(endpoint, location.href);
    if (api.origin !== location.origin || api.username || api.password) return;
    const preview = api.pathname.match(/\/versions\/(\d+)$/);
    const revision = preview?.[1] ?? null;
    const button = document.createElement('button');
    button.id = 'version-history';
    button.type = 'button';
    button.className = 'editor-icon';
    button.title = 'Version history';
    button.setAttribute('aria-label', button.title);
    button.innerHTML = '<svg aria-hidden="true" viewBox="0 0 24 24"><path d="M3 5v5h5M3.3 10a9 9 0 1 1 1 6M12 7v5l3 2"/></svg>';
    const saveButton = document.getElementById('save');
    if (saveButton?.parentElement === masthead) saveButton.before(button);
    else masthead.append(button);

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
        link.innerHTML = '<svg aria-hidden="true" viewBox="0 0 24 24"><path d="M4 12h16m-7-7 7 7-7 7"/></svg><span>Back to current</span>';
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

    bindVersions({ button, apiUrl: api.href, revision, beforeOpen, loadedVersion: () => ready && loadedVersion() });
}, { once: true });
