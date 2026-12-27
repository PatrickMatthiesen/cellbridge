import { pictureUploadError, pictureUploadLimit } from '../../editor-images.js';
import { drafts } from '../access.js';
import { authoring, objects } from '../controls.js';
import { model } from '../document/sources.js';
import { updateObjectControls } from './controls.js';

export function showPicturePicker(kind) {
    const replacing = kind === 'picture';
    const inserting = kind === 'upload';
    authoring.uploadFields.hidden = !(replacing || inserting);
    authoring.fileLabel.textContent = replacing ? 'Change picture' : 'Picture file';
    authoring.file.value = authoring.alt.value = '';
    authoring.resetPicture.hidden = true;
    authoring.replacementHelp.hidden = !replacing;
    authoring.resize.hidden = !replacing;
    authoring.altField.hidden = !inserting;
    clearPicturePreview();
}

export function clearPicturePreview() {
    authoring.preview.hidden = true;
    delete authoring.preview.dataset.align;
    authoring.image.removeAttribute('src');
    authoring.pictureSize.textContent = '';
}

export function readPictureFile(file, signal = new AbortController().signal) {
    if (file.size === 0 || file.size > pictureUploadLimit) throw new Error(pictureUploadError);
    return readPictureData(file, signal).then(async data => {
        signal.throwIfAborted();
        const type = data.startsWith('iVBORw0KGg') ? 'png' : data.startsWith('/9j/') ? 'jpeg' : null;
        if (!type) throw new Error('Choose a PNG or JPEG picture.');
        const url = `data:image/${type};base64,${data}`;
        return { data, url, ...await pictureDimensions(url, signal) };
    });
}

function readPictureData(file, signal) {
    const reader = new FileReader();
    const abort = () => reader.abort();
    signal.addEventListener('abort', abort);
    return new Promise((resolve, reject) => {
        reader.onload = () => resolve(reader.result.slice(reader.result.indexOf(',') + 1));
        reader.onerror = () => reject(new Error('The picture file could not be read.'));
        reader.onabort = () => reject(signal.reason);
        reader.readAsDataURL(file);
    }).finally(() => signal.removeEventListener('abort', abort));
}

function pictureDimensions(url, signal) {
    const image = new Image();
    let abort;
    return new Promise((resolve, reject) => {
        abort = () => {
            image.onload = image.onerror = null;
            image.removeAttribute('src');
            reject(signal.reason);
        };
        signal.addEventListener('abort', abort);
        image.onload = () => {
            const { naturalWidth, naturalHeight } = image;
            if (!naturalWidth || !naturalHeight) {
                reject(new Error('This picture could not be opened.'));
                return;
            }
            if (naturalWidth > 8192 || naturalHeight > 8192 || naturalWidth * naturalHeight > 16 * 1024 * 1024) {
                reject(new Error('Choose a picture up to 8,192 pixels per side and 16,777,216 pixels in total.'));
                return;
            }
            const page = model.revision.layout?.page;
            const fitWidth = Math.max(1, (page?.width ?? 612) - (page?.left ?? 72) - (page?.right ?? 72));
            const fitHeight = Math.max(1, (page?.height ?? 792) - (page?.top ?? 72) - (page?.bottom ?? 72));
            const scale = Math.min(0.75, Math.min(1440, fitWidth) / naturalWidth, Math.min(1440, fitHeight) / naturalHeight);
            const points = pixels => Math.max(1, Number((pixels * scale).toFixed(2)));
            resolve({ width: points(naturalWidth), height: points(naturalHeight) });
        };
        image.onerror = () => reject(new Error('This picture could not be opened.'));
        image.src = url;
    }).finally(() => signal.removeEventListener('abort', abort));
}

export function renderPicturePreview(pending) {
    const replacing = pending.kind === 'picture';
    const url = pending.image?.url ?? pending.picture?.dataUrl;
    if (!url) {
        clearPicturePreview();
        return;
    }
    if (authoring.image.getAttribute('src') !== url) authoring.image.src = url;
    authoring.preview.hidden = false;
    if (replacing) updatePictureSize();
    else authoring.pictureSize.textContent = `${pending.image.width} × ${pending.image.height} pt`;
}

export function formatDimension(value) {
    return String(Number(value.toFixed(2)));
}

function pictureDimension(input, field) {
    const { initial, picture } = drafts.object;
    return input.valueAsNumber === Number(initial[field]) ? picture[field] : input.valueAsNumber;
}

export function pictureDragSize(drag, pointer, ratio) {
    const x = (pointer.clientX - drag.x) / drag.scale;
    const y = (pointer.clientY - drag.y) / drag.scale;
    // Project the pointer movement onto the diagonal when the aspect ratio is locked.
    const heightDelta = ratio ? (x * ratio + y) / (ratio * ratio + 1) : y;
    return boundedPictureSize(drag.width + x, drag.height + heightDelta, ratio, false);
}

export function lockPictureDimensions() {
    if (!objects.lock.checked || !drafts.object.dimension.validity.valid) return;
    const { dimension, ratio } = drafts.object;
    if (dimension === objects.width) objects.height.value = formatDimension(pictureDimension(dimension, 'width') / ratio);
    else objects.width.value = formatDimension(pictureDimension(dimension, 'height') * ratio);
}

export function updatePictureSize() {
    const { picture } = drafts.object;
    for (const field of ['width', 'height']) {
        const input = objects[field];
        if (!input.validity.valid && input.valueAsNumber !== Number(drafts.object.initial[field])) return;
    }
    const width = pictureDimension(objects.width, 'width');
    const height = pictureDimension(objects.height, 'height');
    const scale = Math.min(4 / 3, 196 / picture.width, 104 / picture.height, 144 / height);
    authoring.frame.style.setProperty('--picture-preview-width', `${width * scale}px`);
    authoring.frame.style.setProperty('--picture-preview-ratio', `${width} / ${height}`);
    const size = `${formatDimension(width)} × ${formatDimension(height)} pt`;
    if (authoring.pictureSize.textContent !== size) authoring.pictureSize.textContent = size;
    drafts.object.previewDimensions = { width, height };
}

export function boundedPictureSize(width, height, ratio, useWidth) {
    const clamp = (value, min, max) => Math.min(max, Math.max(min, value));
    if (ratio) {
        const min = Math.max(1, 1 / ratio);
        const max = Math.min(1440, 1440 / ratio);
        if (min > max) return;
        height = clamp(useWidth ? width / ratio : height, min, max);
        width = height * ratio;
    }
    return { width: clamp(width, 1, 1440), height: clamp(height, 1, 1440) };
}

export function resizePicture(size, dimension = objects.height) {
    if (!size) return;
    objects.width.value = formatDimension(size.width);
    objects.height.value = formatDimension(size.height);
    drafts.object.dimension = dimension;
    updatePictureSize();
    updateObjectControls();
}
