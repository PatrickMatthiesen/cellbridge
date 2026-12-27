const loading = document.querySelector('#notes-loading');
const showLoading = () => { loading.textContent = 'Checking notes…'; };
if (loading) {
    document.querySelector('.notes-search').addEventListener('submit', showLoading);
    document.querySelector('a[rel="next"]')?.addEventListener('click', event => {
        if (!event.metaKey && !event.ctrlKey && !event.shiftKey && !event.altKey) showLoading();
    });
    window.addEventListener('pageshow', () => { loading.textContent = ''; });
}

if (navigator.clipboard?.writeText) {
    for (const copy of document.querySelectorAll('.note-copy')) {
        const button = copy.querySelector('button');
        const field = copy.querySelector('input');
        const status = copy.querySelector('[role="status"]');
        button.hidden = false;
        button.addEventListener('click', async () => {
            try {
                await navigator.clipboard.writeText(field.value);
                status.textContent = 'Copied.';
            } catch {
                field.focus();
                field.select();
                status.textContent = 'Copy the selected link.';
            }
        });
    }
}
