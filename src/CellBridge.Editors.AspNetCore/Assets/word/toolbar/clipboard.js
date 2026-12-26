import { closeHistory } from '../../word-engine.js';
import { drafts, editing, editorIsEditable, writeBlocked } from '../access.js';
import { byId } from '../controls.js';
import { protectedFormattingTarget } from '../document/selection.js';
import { transferPicture } from '../objects/picture-transfer.js';
import { showNotice } from '../save/notice.js';
import { sync, view } from '../session.js';

const cut = byId('word-cut');
const copy = byId('word-copy');
const paste = byId('word-paste');
let pending = false;

function canWriteHTML() {
    return navigator.clipboard?.write && window.ClipboardItem;
}

function writable() {
    return editorIsEditable() && !writeBlocked() && !drafts.object && !view.composing &&
        !protectedFormattingTarget(view.state);
}

export function updateClipboard() {
    const clipboard = navigator.clipboard;
    const canCopy = canWriteHTML() || clipboard?.writeText;
    const canPaste = clipboard?.read || clipboard?.readText;
    const selected = !view.state.selection.empty && !protectedFormattingTarget(view.state);
    copy.disabled = Boolean(pending || !canCopy || !selected || drafts.object);
    cut.disabled = copy.disabled || !editing.canEdit || !writable();
    paste.disabled = pending || !canPaste || !writable();
    for (const button of [copy, cut, paste]) {
        const available = button === paste ? canPaste : canCopy;
        if (!available) button.dataset.reason = 'Use the keyboard shortcut in this browser.';
        else if (!selected && button !== paste) button.dataset.reason = 'Select text first.';
        else delete button.dataset.reason;
    }
}

async function writeSelection() {
    const { dom, text } = view.serializeForClipboard(view.state.selection.content());
    if (!canWriteHTML()) return navigator.clipboard.writeText(text);
    await navigator.clipboard.write([new ClipboardItem({
        'text/html': new Blob([dom.innerHTML], { type: 'text/html' }),
        'text/plain': new Blob([text], { type: 'text/plain' }),
    })]);
}

async function readClipboard() {
    if (!navigator.clipboard.read) return { text: await navigator.clipboard.readText() };
    const [item] = await navigator.clipboard.read();
    if (!item) return {};
    const content = async type => item.types.includes(type) ? (await item.getType(type)).text() : '';
    const text = await content('text/plain');
    const html = await content('text/html');
    const image = item.types.find(type => /^image\/(png|jpeg)$/.test(type));
    if (image && !text.trim()) return { image: await item.getType(image) };
    return { text, html };
}

async function execute(button) {
    if (pending || button.disabled) return;
    const { doc, selection } = view.state;
    const mode = editing.mode;
    const focus = document.activeElement;
    pending = true;
    updateClipboard();
    try {
        let data;
        try {
            if (button === paste) data = await readClipboard();
            else await writeSelection();
        } catch {
            if (!sync.failure) showNotice('Could not access the clipboard. Use the keyboard shortcut for ' +
                button.getAttribute('aria-label') + '.');
            return;
        }
        // A permission prompt can outlive the selection or a document refresh.
        if (view.state.doc !== doc || !selection.eq(view.state.selection) || editing.mode !== mode ||
            document.activeElement !== focus && document.activeElement !== document.body ||
            drafts.object || button !== copy && !writable()) return;
        view.focus();
        if (button === copy) return;
        if (button === cut) {
            if (editing.canEdit) view.dispatch(closeHistory(view.state.tr.deleteSelection()).scrollIntoView());
        } else if (data.image) {
            transferPicture(view.dom, { files: [data.image] });
            return;
        } else if (data.html || data.text) {
            // Use the same HTML sanitizer, suggestion handling and selection
            // checks as a browser paste. Keep the edit as one undo step.
            const event = { clipboardData: { getData: type => (type === 'text/html' ? data.html : data.text) || '' } };
            view.dispatch(closeHistory(view.state.tr));
            if (data.html) view.pasteHTML(data.html, event);
            else view.pasteText(data.text, event);
        } else {
            if (!sync.failure) showNotice('Copy text or a PNG or JPEG picture first.');
            return;
        }
        view.dispatch(closeHistory(view.state.tr));
    } finally {
        pending = false;
        updateClipboard();
    }
}

export function bindClipboard() {
    for (const button of [cut, copy, paste]) button.addEventListener('click', () => void execute(button));
}
