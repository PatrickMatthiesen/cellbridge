const focusButton = document.getElementById('focus-mode');
const zoom = document.getElementById('zoom');
const editor = document.getElementById('editor');
const findPanel = document.getElementById('find-panel');

function setFocusMode(enabled) {
    document.body.classList.toggle('focused', enabled);
    focusButton.setAttribute('aria-pressed', String(enabled));
    focusButton.title = enabled ? 'Exit focus mode (Escape)' : 'Focus mode';
}

focusButton.addEventListener('click', () => {
    setFocusMode(!document.body.classList.contains('focused'));
    editor.querySelector('.ProseMirror')?.focus({ preventScroll: true });
});

// Restore the tools before the editor handles its Alt+F10 shortcut.
document.addEventListener('keydown', event => {
    if (event.isComposing || !document.body.classList.contains('focused')) return;
    if (event.altKey && event.key === 'F10' && editor.contains(event.target)) {
        setFocusMode(false);
    } else if (event.key === 'Escape' && findPanel.hidden) {
        setFocusMode(false);
    }
}, true);

zoom.addEventListener('change', () => {
    document.documentElement.style.setProperty('--zoom', zoom.value);
});
document.getElementById('print').addEventListener('click', () => window.print());
