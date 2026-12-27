(() => {
    const buttons = [];
    let checking = false;
    for (const row of document.querySelectorAll('[data-check-export="true"]')) {
        const check = row.querySelector('button');
        const download = row.querySelector('a[download]');
        const status = row.querySelector('[role="status"]');
        buttons.push(check);
        check.hidden = false;
        download.hidden = true;

        check.addEventListener('click', async () => {
            if (checking) return;
            checking = true;
            for (const button of buttons) button.setAttribute('aria-disabled', 'true');
            download.hidden = true;
            status.textContent = 'Checking this revision…';
            try {
                const response = await fetch(download.href, {
                    method: 'HEAD',
                    mode: 'same-origin',
                    redirect: 'manual',
                    cache: 'no-store',
                    signal: AbortSignal.timeout(30000),
                });
                switch (response.status) {
                    case 200:
                        download.hidden = false;
                        status.textContent = 'File ready to download.';
                        break;
                    case 409:
                        status.textContent = 'This save is incomplete and cannot be downloaded. Check an older revision.';
                        break;
                    case 422:
                        status.textContent = 'This revision cannot be exported as a OneNote file. Check an older revision.';
                        break;
                    case 401:
                    case 403:
                    case 404:
                        status.textContent = 'This revision is unavailable. Refresh the history to check your access and the available revisions.';
                        break;
                    default:
                        status.textContent = response.type === 'opaqueredirect'
                            ? 'Your session may have expired. Reload the page to sign in.'
                            : 'Could not check this revision. Try again.';
                }
            } catch {
                status.textContent = 'Could not check this revision. Try again.';
            } finally {
                checking = false;
                for (const button of buttons) button.removeAttribute('aria-disabled');
            }
        });
    }
})();
