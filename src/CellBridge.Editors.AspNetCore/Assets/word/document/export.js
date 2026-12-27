import { isDocumentImage } from '../../editor-images.js';
import { showNotice } from '../save/notice.js';
import { DOMSerializer } from '../../word-engine.js';
import { drafts, editing } from '../access.js';
import { byId, controls } from '../controls.js';
import { sync, view } from '../session.js';
import { validLink } from './format.js';
import { blockDOM, noteBody, noteMarker } from './preview.js';
import { schema } from './schema.js';

const download = byId('word-export-html');
let exporting = false;

export function updateExport() {
    download.disabled = exporting || !view || Boolean(drafts.object || drafts.review || drafts.comment ||
        editing.reviewing || sync.reconciling);
}

function renderBlock(html, serializer, block) {
    const { notes, key } = block.attrs;
    if (!notes?.length) return serializer.serializeNode(block, { document: html });
    // Editable notes are decorations in the editor. Insert them at their
    // current offsets without including pagination or selection widgets.
    const paragraph = DOMSerializer.renderSpec(html, blockDOM(block.attrs)).dom;
    let offset = 0;
    for (const note of notes) {
        serializer.serializeFragment(block.content.cut(offset, note.offset), { document: html }, paragraph);
        paragraph.append(DOMSerializer.renderSpec(html, noteMarker(note, key)).dom);
        offset = note.offset;
    }
    serializer.serializeFragment(block.content.cut(offset), { document: html }, paragraph);
    for (const note of notes) paragraph.append(DOMSerializer.renderSpec(html, noteBody(note, key)).dom);
    return paragraph;
}

function documentHTML(title) {
    const html = document.implementation.createHTMLDocument(title);
    html.documentElement.lang = document.documentElement.lang;
    const charset = html.createElement('meta');
    charset.setAttribute('charset', 'utf-8');
    html.head.prepend(charset);
    const style = html.createElement('style');
    style.textContent = `
body { max-width: 48rem; margin: 2rem auto; padding: 0 1rem; font: 11pt/1.35 Calibri, Arial, sans-serif; }
p, li, h1, h2, h3, blockquote { white-space: pre-wrap; overflow-wrap: anywhere; min-height: 1em; }
[data-align="center"] { text-align: center; }
[data-align="right"] { text-align: right; }
[data-align="justify"] { text-align: justify; }
[data-page-start] { break-before: page; }
table { border-collapse: collapse; max-width: 100%; }
td, th { vertical-align: top; }
table :is(p, h1, h2, h3) { margin: 0; }
.word-footnote { display: block; font-size: smaller; }
img, svg { max-width: 100%; height: auto; }`;
    html.head.append(style);
    const serializer = DOMSerializer.fromSchema(schema);
    let list;
    view.state.doc.forEach(block => {
        const content = renderBlock(html, serializer, block);
        if (block.attrs.list) {
            const tag = block.attrs.list === 'ordered' ? 'ol' : 'ul';
            if (list?.localName !== tag) {
                list = html.createElement(tag);
                html.body.append(list);
            }
            const item = html.createElement('li');
            item.append(content);
            list.append(item);
        } else {
            list = null;
            html.body.append(content);
        }
    });
    for (const element of html.querySelectorAll('button, .review-symbol, .revision-delete')) element.remove();
    for (const element of html.querySelectorAll('.word-link')) {
        if (!validLink(element.title)) continue;
        const link = html.createElement('a');
        link.href = element.title;
        link.append(...element.childNodes);
        element.replaceWith(link);
    }
    for (const element of html.body.querySelectorAll('*')) {
        if (element.matches('img') && !isDocumentImage(element.getAttribute('src')) &&
            !/^data:image\/(png|jpeg|gif|webp);base64,/i.test(element.src)) {
            element.replaceWith(element.alt);
            continue;
        }
        for (const attr of element.getAttributeNames()) {
            if (attr.startsWith('data-') && !['data-align', 'data-page-start'].includes(attr) ||
                ['contenteditable', 'tabindex', 'title', 'aria-keyshortcuts', 'aria-haspopup', 'aria-controls'].includes(attr) ||
                attr === 'role' && element.getAttribute('role') === 'button') element.removeAttribute(attr);
        }
    }
    return html;
}

const pictureConcurrency = 4;
const pictureDeadlineMs = 30_000;

async function pictureDataUrl(source, signal) {
    const response = await fetch(source, { credentials: 'same-origin', mode: 'same-origin', redirect: 'error', signal });
    signal.throwIfAborted();
    const type = response.headers.get('Content-Type');
    if (!response.ok || !['image/png', 'image/jpeg'].includes(type)) throw new Error();
    const blob = await response.blob();
    signal.throwIfAborted();
    const reader = new FileReader();
    const abort = () => reader.abort();
    signal.addEventListener('abort', abort);
    try {
        return await new Promise((resolve, reject) => {
            reader.onload = () => resolve(reader.result);
            reader.onerror = reader.onabort = reject;
            reader.readAsDataURL(blob);
        });
    } finally {
        signal.removeEventListener('abort', abort);
    }
}

async function embedPictures(pictures) {
    const sources = new Map();
    for (const picture of pictures) {
        const source = picture.getAttribute('src');
        if (!isDocumentImage(source)) continue;
        if (!sources.has(source)) sources.set(source, []);
        sources.get(source).push(picture);
    }
    if (!sources.size) return;

    const controller = new AbortController();
    const { signal } = controller;
    const abort = () => controller.abort();
    const timeout = setTimeout(abort, pictureDeadlineMs);
    window.addEventListener('pagehide', abort);
    const pending = sources.entries();
    async function worker() {
        for (const [source, targets] of pending) {
            signal.throwIfAborted();
            const url = await pictureDataUrl(source, signal);
            signal.throwIfAborted();
            for (const picture of targets) picture.src = url;
        }
    }

    try {
        const cancelled = new Promise((_, reject) =>
            signal.addEventListener('abort', () => reject(signal.reason), { once: true }));
        const workers = Array.from({ length: Math.min(pictureConcurrency, sources.size) }, worker);
        await Promise.race([Promise.all(workers), cancelled]);
        signal.throwIfAborted();
    } finally {
        clearTimeout(timeout);
        window.removeEventListener('pagehide', abort);
        abort();
    }
}

export function bindExport() {
    download.addEventListener('click', async () => {
        updateExport();
        if (download.disabled || view.composing) return;
        const name = controls.name.textContent.replace(/\.docx$/i, '') || 'Document';
        exporting = true;
        updateExport();
        try {
            const html = documentHTML(name);
            if (html.images.length) await embedPictures(html.images);
            const url = URL.createObjectURL(new Blob(['<!doctype html>\n', html.documentElement.outerHTML],
                { type: 'text/html;charset=utf-8' }));
            const link = document.createElement('a');
            link.href = url;
            link.download = name + '.html';
            link.click();
            setTimeout(() => URL.revokeObjectURL(url), 1000);
        } catch {
            showNotice('Could not export this document with its pictures. Check your connection and try again.');
        } finally {
            exporting = false;
            updateExport();
        }
    });
}
