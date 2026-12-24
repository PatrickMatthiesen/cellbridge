import { drafts, editing, objectEditsAvailable } from '../access.js';
import { authoring, element, linkDialog, objects, paragraphDialog } from '../controls.js';
import { model } from '../document/sources.js';
import { showNotice } from '../save/notice.js';
import { sync, view } from '../session.js';
import { tableZoom } from '../tables/selection.js';
import { formatPainter } from '../toolbar/painter.js';
import { updateObjectControls } from './controls.js';
import { closeObjectEdit, openObjectEdit, submitDirectAuthoring } from './editor.js';
import {
    boundedPictureSize, formatDimension, pictureDimensions, pictureDragSize, pictureUploadLimit, readPictureData,
    renderPicturePreview, resizePicture, updatePictureSize,
} from './picture-fields.js';
import { objectProjection, sameObjectLayout } from './target.js';
import { objectValues } from './values.js';

async function previewPicture() {
    const pending = drafts.object;
    const inserting = pending.kind === 'upload';
    const [file] = authoring.file.files;
    pending.read?.abort();
    pending.fileSelected = Boolean(file);
    pending.image = null;
    const read = file ? new AbortController() : null;
    pending.read = read;
    const isCurrent = () => drafts.object === pending && pending.read === read;
    renderPicturePreview(pending);
    objects.error.textContent = '';
    updateObjectControls();
    if (!file) {
        if (inserting && !objects.dialog.open) closeObjectEdit();
        return;
    }
    if (inserting) objects.status.textContent = 'Loading picture…';
    try {
        if (file.size > pictureUploadLimit) throw new Error('Choose a picture under 1.4 MiB.');
        const data = await readPictureData(file, read.signal);
        if (!isCurrent()) return;
        const type = data.startsWith('iVBORw0KGg') ? 'png' : data.startsWith('/9j/') ? 'jpeg' : null;
        if (!type) throw new Error('Choose a PNG or JPEG picture.');
        const url = `data:image/${type};base64,${data}`;
        const dimensions = await pictureDimensions(url, read.signal);
        if (!isCurrent()) return;
        pending.image = { data, url, ...dimensions };
        renderPicturePreview(pending);
    } catch (error) {
        if (!isCurrent()) return;
        if (inserting && !objects.dialog.open) {
            objects.status.textContent = '';
            closeObjectEdit();
            showNotice(error.message);
        } else objects.error.textContent = error.message;
    } finally {
        if (isCurrent()) {
            pending.read = null;
            if (inserting) objects.status.textContent = '';
            updateObjectControls();
        }
    }
    if (inserting && pending.image && drafts.object === pending) await submitDirectAuthoring(pending);
}

export function bindPictureResize(node, dom) {
    let drag;
    for (const image of dom.querySelectorAll('img[data-object-edit="picture"]')) {
        const frame = element('span', '', 'word-picture-frame');
        const handle = element('span', '', 'word-picture-handle');
        handle.title = 'Drag to resize picture';
        handle.setAttribute('aria-hidden', 'true');
        image.replaceWith(frame);
        frame.append(image, handle);
        handle.addEventListener('click', event => event.stopPropagation());
        handle.addEventListener('pointerdown', event => {
            if (event.button !== 0 || event.isPrimary === false) return;
            drag?.abort();
            drag = new AbortController();
            startPictureResize(event, node, image, drag);
        });
    }
    return () => drag?.abort();
}

function startPictureResize(event, node, image, listeners) {
    const handle = event.currentTarget;
    const pending = drafts.object;
    const { key, layout } = node.attrs;
    const available = () => editing.canEdit && objectEditsAvailable() && !formatPainter && !view.composing && !paragraphDialog.open &&
        !linkDialog.open && !drafts.comment && !sync.peerRefreshPending && view.dom.contains(image) && !image.closest('[inert]') &&
        drafts.object === pending && (!pending || pending.trigger === image && !pending.stale && !pending.drag) &&
        sameObjectLayout(layout, model.sourceByKey.get(key));
    const selection = document.getSelection();
    if (!available() || (selection && !selection.isCollapsed && selection.containsNode(image, true))) return;
    const picture = objectProjection(layout, 'picture', image.hasAttribute('data-table-paragraph')
        ? Number(image.dataset.tableParagraph) : undefined);
    const rect = image.getBoundingClientRect();
    if (!picture || !(rect.width > 0 && rect.height > 0 && picture.width > 0 && picture.height > 0)) return;
    const { width, height } = picture;
    const ratio = !pending || objects.lock.checked ? width / height : null;
    // Measure the rendered scale, including document zoom and max-width inside a narrow cell.
    const drag = { x: event.clientX, y: event.clientY, width, height, scale: rect.width / width };
    const zoom = tableZoom(image);
    const guide = element('div', '', 'word-picture-guide');
    const preview = document.createElement('img');
    preview.src = pending?.image?.url ?? image.src;
    const label = element('span', '');
    guide.setAttribute('aria-hidden', 'true');
    guide.append(preview, label);
    const options = { signal: listeners.signal, capture: true };
    event.preventDefault();
    handle.setPointerCapture(event.pointerId);
    const stop = () => listeners.abort();
    listeners.signal.addEventListener('abort', () => {
        guide.remove();
        if (handle.hasPointerCapture?.(event.pointerId)) handle.releasePointerCapture(event.pointerId);
    }, { once: true });
    window.addEventListener('blur', stop, { signal: listeners.signal });
    document.addEventListener('keydown', key => {
        if (key.key !== 'Escape') return;
        key.preventDefault();
        key.stopPropagation();
        stop();
    }, options);
    const move = pointer => {
        if (event.pointerId !== pointer.pointerId) return;
        if (pointer.type !== 'pointermove') stop();
        if (pointer.type === 'pointercancel' || pointer.type === 'lostpointercapture') return;
        if (!image.isConnected || zoom !== tableZoom(image)) return stop();
        const size = pictureDragSize(drag, pointer, ratio);
        if (!size || Math.hypot(pointer.clientX - drag.x, pointer.clientY - drag.y) < 3) {
            guide.remove();
            return;
        }
        if (pointer.type === 'pointerup') {
            if (!available()) return;
            // A dirty properties panel owns its draft, including any pending replacement and alt text.
            if (pending) resizePicture(size);
            else openObjectEdit(node, image, { size });
            return;
        }
        const { left, top } = image.getBoundingClientRect();
        Object.assign(guide.style, {
            left: left + 'px', top: top + 'px',
            width: size.width * drag.scale + 'px', height: size.height * drag.scale + 'px',
        });
        label.textContent = `${formatDimension(size.width)} × ${formatDimension(size.height)} pt`;
        label.style.left = Math.max(4, Math.min(pointer.clientX + 12, window.innerWidth - 160)) + 'px';
        label.style.top = Math.max(4, pointer.clientY - 32) + 'px';
        if (!guide.isConnected) document.body.append(guide);
    };
    for (const type of ['pointermove', 'pointerup', 'pointercancel', 'lostpointercapture'])
        document.addEventListener(type, move, options);
    return stop;
}

export function bindPictures() {
    authoring.file.addEventListener('cancel', event => {
        event.stopPropagation(); // Cancel the file chooser only, leaving an open picture editor intact.
        if (drafts.object?.kind === 'upload' && !objects.dialog.open && !drafts.object.fileSelected) closeObjectEdit();
    });
    authoring.file.addEventListener('change', () => {
        if (['upload', 'picture'].includes(drafts.object?.kind) && !authoring.file.disabled) void previewPicture();
    });
    authoring.resetPicture.addEventListener('click', () => {
        if (drafts.object?.kind !== 'picture' || authoring.resetPicture.disabled) return;
        drafts.object.read?.abort();
        drafts.object.read = drafts.object.image = null;
        drafts.object.fileSelected = false;
        authoring.file.value = '';
        objects.error.textContent = '';
        renderPicturePreview(drafts.object);
        updateObjectControls();
        authoring.file.focus();
    });
    authoring.resize.addEventListener('pointerdown', event => {
        if (drafts.object?.kind !== 'picture' || authoring.resize.disabled || drafts.object.drag || event.button !== 0) return;
        const { width, height } = drafts.object.previewDimensions;
        const scale = authoring.frame.getBoundingClientRect().width / width;
        if (!scale) return;
        drafts.object.drag = {
            id: event.pointerId, x: event.clientX, y: event.clientY, width, height, scale,
            values: objectValues('picture'), dimension: drafts.object.dimension,
        };
        event.preventDefault();
        authoring.resize.focus({ preventScroll: true });
        authoring.resize.setPointerCapture(event.pointerId);
    });
    authoring.resize.addEventListener('pointermove', event => {
        const drag = drafts.object?.drag;
        if (!drag || drag.id !== event.pointerId || authoring.resize.disabled) return;
        resizePicture(pictureDragSize(drag, event, objects.lock.checked && drafts.object.ratio));
    });
    authoring.resize.addEventListener('pointercancel', event => {
        const drag = drafts.object?.drag;
        if (!drag || drag.id !== event.pointerId) return;
        objects.width.value = drag.values.width;
        objects.height.value = drag.values.height;
        drafts.object.dimension = drag.dimension;
        drafts.object.drag = null;
        updatePictureSize();
        updateObjectControls();
    });
    for (const type of ['pointerup', 'lostpointercapture']) {
        authoring.resize.addEventListener(type, event => {
            if (drafts.object?.drag?.id === event.pointerId) drafts.object.drag = null;
        });
    }
    authoring.resize.addEventListener('keydown', event => {
        const { key } = event;
        if (drafts.object?.kind !== 'picture' || authoring.resize.disabled || drafts.object.drag ||
            !['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(key) ||
            event.altKey || event.ctrlKey || event.metaKey) return;
        const { width, height } = drafts.object.previewDimensions;
        const step = event.shiftKey ? 10 : 1;
        const horizontal = key === 'ArrowLeft' || key === 'ArrowRight';
        const delta = key === 'ArrowRight' || key === 'ArrowDown' ? step : -step;
        event.preventDefault();
        const size = boundedPictureSize(horizontal ? width + delta : width, horizontal ? height : height + delta,
            objects.lock.checked && drafts.object.ratio, horizontal);
        resizePicture(size, horizontal ? objects.width : objects.height);
    });
}
