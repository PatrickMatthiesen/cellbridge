import { byId, canvas, objects, pictureAlt, stage } from './dom.js';
import { pictureCommand, pictureDraftDirty } from './drafts.js';
import { layoutPicture, renderPicture } from './drawing.js';
import { slidePoint } from './geometry.js';
import { canOpenSlidePanel, mayAuthor, objectCommandBlocked, pictureAvailable, pictureCurrent } from './guards.js';
import { drafts, interaction, model, selection } from './state.js';
import { showError, updateDraftWarning, updateSaveStatus } from './status.js';

export function createPictures({ runEdit, selectObject, selectSlide, updateControls }) {
    const pictureTools = byId('picture-tools');
    const picturePreview = byId('picture-preview');
    const pictureEdges = { left: 'right', right: 'left', top: 'bottom', bottom: 'top' };
    const noCrop = { left: 0, top: 0, right: 0, bottom: 0 };

    let pickedImage;

    function pictureMenuItems(shape, onObject) {
        if (drafts.picture || !pictureAvailable(shape)) return [];
        const revision = model.version;
        return ['replace-image', 'picture-crop', 'picture-alt'].map(id => ({
            id, label: byId(id).getAttribute('aria-label'), icon: byId(id).querySelector('svg'),
            aliases: id === 'picture-alt' ? 'image description accessibility' : 'image photo',
            run: onObject(() => { if (revision === model.version) beginPictureEdit(id, shape); }),
        }));
    }

    function beginPictureEdit(id, shape) {
        if (drafts.picture || interaction.gesture || !pictureAvailable(shape) || !canOpenSlidePanel()) return;
        const draft = { shape, slide: model.deck.slides[model.index], number: model.index, version: model.version };
        if (id === 'replace-image') {
            pickedImage = { slide: draft.slide, replacement: { ...draft, frame: selection.frame } };
            byId('image-file').click();
            return;
        }
        if (id === 'picture-crop') {
            draft.crop = { ...noCrop, ...shape.drawing.crop };
            // The source canvas includes any blank margins imported from PowerPoint.
            draft.extent = Object.fromEntries(Object.entries(draft.crop).map(([edge, value]) => [edge, Math.min(0, value)]));
            const preview = renderPicture(shape.drawing);
            if (!preview) return;
            const scale = Math.min(46 / shape.width, 32 / shape.height);
            preview.style.width = shape.width * scale + 'px';
            preview.style.height = shape.height * scale + 'px';
            preview.style.transform = pictureFlip(shape.drawing);
            picturePreview.replaceChildren(preview);
        } else {
            pictureAlt.value = shape.drawing.altText ?? '';
            draft.initial = pictureAlt.value;
        }
        drafts.picture = draft;
        if (!draft.crop && window.CellBridgeSidePanel) {
            window.CellBridgeSidePanel.open({
                id: 'slides-picture-alt',
                title: 'Picture alt text',
                content: pictureTools,
                canClose: () => !drafts.picture?.saving,
                onClose: () => {
                    if (drafts.picture) closePictureEdit(false);
                },
                restoreFocus: () => objects.get(selection.shape) ?? canvas,
                focus: false,
            });
        }
        updateControls();
        (draft.layer?.querySelector('button') ?? pictureAlt).focus({ preventScroll: true });
    }

    function closePictureEdit(focus) {
        const draft = drafts.picture;
        if (!draft) return;
        draft.layer?.remove();
        drafts.picture = undefined;
        picturePreview.replaceChildren();
        pictureAlt.value = '';
        if (window.CellBridgeSidePanel?.isOpen('slides-picture-alt')) {
            window.CellBridgeSidePanel.close({ restoreFocus: false });
        }
        updateDraftWarning();
        updateControls();
        if (focus) objects.get(selection.shape)?.focus({ preventScroll: true });
    }

    async function applyPictureEdit() {
        const draft = drafts.picture;
        if (!draft || draft.saving || !pictureCurrent(draft) || draft.drag || byId('picture-apply').disabled) return;
        if (!pictureDraftDirty()) return closePictureEdit(true);
        draft.saving = true;
        const saved = await runEdit(pictureCommand(draft));
        draft.saving = false;
        if (saved) closePictureEdit(document.activeElement === document.body || pictureTools.contains(document.activeElement));
        else updatePictureTools();
    }

    function positionPictureTools() {
        if (pictureTools.hidden || window.CellBridgeSidePanel?.isOpen('slides-picture-alt')) return;
        const bounds = stage.getBoundingClientRect();
        const anchor = objects.get(drafts.picture?.shape ?? selection.shape)?.getBoundingClientRect() ?? bounds;
        const { width, height } = pictureTools.getBoundingClientRect();
        const gap = drafts.picture ? 10 : 54;
        const above = anchor.top - bounds.top, below = bounds.bottom - anchor.bottom;
        const y = above >= height + gap || above > below ? anchor.top - gap - height : anchor.bottom + gap;
        // Keep the middle grip reachable when a full-slide picture leaves no space outside.
        const x = Math.max(above, below) < height + gap ? anchor.right - width - 18 :
            (anchor.left + anchor.right - width) / 2;
        pictureTools.style.left = Math.max(8, Math.min(window.innerWidth - width - 8,
            Math.max(bounds.left + 4, Math.min(x, bounds.right - width - 4)))) + 'px';
        pictureTools.style.top = Math.max(bounds.top + 4, Math.min(y, bounds.bottom - height - 4)) + 'px';
    }

    function updatePictureTools() {
        const draft = drafts.picture;
        pictureTools.hidden = model.presenting || (!draft && !pictureAvailable(selection.shape));
        if (pictureTools.hidden) return;
        byId('picture-actions').hidden = Boolean(draft);
        byId('picture-edit').hidden = !draft;
        pictureAlt.hidden = !draft || Boolean(draft.crop);
        picturePreview.hidden = byId('picture-reset').hidden = !draft?.crop;
        let message = '';
        if (draft) {
            const stale = draft.version !== model.version || model.deck.slides[draft.number] !== draft.slide || model.peerRefreshPending;
            const selected = draft.shape === selection.shape && model.deck.slides[model.index] === draft.slide;
            const locked = !pictureCurrent(draft) || Boolean(draft.saving);
            byId('picture-resume').hidden = selected || stale || draft.saving;
            byId('picture-cancel').disabled = Boolean(draft.saving);
            pictureAlt.readOnly = byId('picture-reset').disabled = locked;
            const tooLong = !draft.crop && pictureAlt.value.length > pictureAlt.maxLength;
            byId('picture-apply').disabled = locked || tooLong || Boolean(draft.drag);
            if (!draft.saving && stale) message = 'The slide changed. Cancel and reopen picture tools.';
            else if (tooLong) message = 'Use up to 1,000 characters.';
            if (draft.crop && selected) {
                if (!draft.layer?.isConnected) createCropLayer(draft);
                for (const handle of draft.layer.querySelectorAll('button')) handle.disabled = locked;
                previewCrop(draft);
            }
            updateSaveStatus();
        }
        byId('picture-status').textContent = message;
        positionPictureTools();
    }

    function pictureFlip(drawing) {
        return `scale(${drawing.flipHorizontal ? -1 : 1}, ${drawing.flipVertical ? -1 : 1})`;
    }

    function createCropLayer(draft) {
        const { drawing } = draft.shape;
        const layer = draft.layer = document.createElement('div');
        layer.className = 'picture-crop';
        layer.style.transform = pictureFlip(drawing);
        const source = renderPicture({ ...drawing, crop: draft.extent, altText: '' });
        const frame = document.createElement('div');
        frame.className = 'picture-crop-window';
        layer.append(source, frame);
        selection.frame.append(layer);
        for (const edge of Object.keys(pictureEdges)) {
            const handle = document.createElement('button');
            handle.type = 'button';
            handle.dataset.crop = edge;
            handle.setAttribute('aria-label', 'Crop ' + edge);
            handle.setAttribute('aria-keyshortcuts', 'ArrowUp ArrowDown ArrowLeft ArrowRight Enter Escape');
            handle.title = 'Drag or use arrow keys to crop. Shift for larger steps. Enter to apply, Esc to cancel.';
            frame.append(handle);
        }
        layer.addEventListener('keydown', pictureKey);
        layer.addEventListener('pointerdown', event => {
            const edge = event.target.dataset.crop;
            if (!edge || event.button !== 0 || !pictureCurrent(draft) || draft.drag) return;
            event.preventDefault();
            event.target.focus({ preventScroll: true });
            layer.setPointerCapture?.(event.pointerId);
            draft.drag = { edge, start: event, initial: draft.crop };
            byId('picture-apply').disabled = true;
        });
        function drag(event) {
            if (!draft.drag || draft.drag.start.pointerId !== event.pointerId) return;
            const { edge, start, initial } = draft.drag;
            const { width, height } = canvas.getBoundingClientRect();
            if (event.type === 'pointercancel' || event.type === 'lostpointercapture' || !pictureCurrent(draft)) {
                draft.crop = initial;
            } else if (width && height) {
                // Invert the frame rotation before converting screen deltas to source fractions.
                const angle = (drawing.rotation ?? 0) * Math.PI / 180;
                const x = event.clientX - start.clientX, y = event.clientY - start.clientY;
                adjustCrop(draft, initial, edge,
                    (x * Math.cos(angle) + y * Math.sin(angle)) * model.deck.width / (width * draft.shape.width),
                    (y * Math.cos(angle) - x * Math.sin(angle)) * model.deck.height / (height * draft.shape.height));
            }
            if (event.type !== 'pointermove') draft.drag = undefined;
            updatePictureTools();
            updateDraftWarning();
        }
        for (const type of ['pointermove', 'pointerup', 'pointercancel', 'lostpointercapture']) layer.addEventListener(type, drag);
    }

    function adjustCrop(draft, initial, edge, dx, dy) {
        const { extent, shape: { drawing } } = draft;
        const opposite = pictureEdges[edge];
        const horizontal = edge === 'left' || edge === 'right';
        const flip = horizontal ? drawing.flipHorizontal : drawing.flipVertical;
        const delta = (horizontal ? dx : dy) * (1 - extent[edge] - extent[opposite]);
        const value = initial[edge] + delta * ((edge === 'left' || edge === 'top') !== Boolean(flip) ? 1 : -1);
        // Keep at least one DrawingML unit on each axis after rounding.
        const limit = Math.min(100000, 99999 - Math.round(initial[opposite] * 100000));
        draft.crop = { ...initial, [edge]: Math.max(extent[edge], Math.min(limit, Math.round(value * 100000)) / 100000) };
    }

    function previewCrop({ layer, crop, extent }) {
        const frame = layer.querySelector('.picture-crop-window');
        for (const handle of frame.children) {
            const edge = handle.dataset.crop;
            const span = 1 - extent[edge] - extent[pictureEdges[edge]];
            frame.style[edge] = (crop[edge] - extent[edge]) * 100 / span + '%';
            handle.setAttribute('aria-label', `Crop ${edge}, ${Number((crop[edge] * 100).toFixed(3))}%`);
        }
        layoutPicture(picturePreview.querySelector('img'), crop);
    }

    function pictureKey(event) {
        if (event.isComposing || event.altKey || !drafts.picture) return;
        const { key, target } = event;
        const edge = target.dataset.crop;
        if (key === 'Escape' && !drafts.picture.saving) closePictureEdit(true);
        else if ((event.ctrlKey || event.metaKey) && key.toLowerCase() === 's' ||
            key === 'Enter' && !event.shiftKey && (edge || target === pictureAlt)) void applyPictureEdit();
        else if (edge && key.startsWith('Arrow') && pictureCurrent(drafts.picture) && !drafts.picture.drag) {
            const step = event.shiftKey ? .1 : .01;
            adjustCrop(drafts.picture, drafts.picture.crop, edge,
                key === 'ArrowLeft' ? -step : key === 'ArrowRight' ? step : 0,
                key === 'ArrowUp' ? -step : key === 'ArrowDown' ? step : 0);
            updatePictureTools();
            updateDraftWarning();
        } else {
            if (target === pictureAlt || key.startsWith('Arrow')) event.stopPropagation();
            return;
        }
        event.preventDefault();
        event.stopPropagation();
    }

    function transferPicture(event, transfer) {
        // A clipboard bitmap can be exposed only as a file item.
        const files = transfer.files?.length ? transfer.files :
            Array.from(transfer.items ?? []).filter(item => item.kind === 'file').map(item => item.getAsFile());
        if (!files.length && !transfer.types?.includes('Files')) return;
        event.preventDefault();
        if (!mayAuthor() || !model.deck.slides[model.index] || interaction.gesture || interaction.thumbnailDrag || window.CellBridgeMenu?.isOpen ||
            document.querySelector('dialog[open]')) return;
        if (files.length !== 1 || !files[0]) {
            showError('Insert one PNG or JPEG picture at a time. If the browser cannot read it, use Picture.', false);
            return;
        }
        const position = event.type === 'drop' ? slidePoint(event, canvas, model.deck) : undefined;
        void insertImage(files[0], model.deck.slides[model.index], position);
    }

    async function insertImage(file, slide, position, replacement) {
        if (!file || !slide || !mayAuthor() || slide !== model.deck.slides[model.index]) return;
        if (replacement && (replacement.frame !== selection.frame || !pictureCurrent(replacement) || drafts.picture)) return;
        const reason = objectCommandBlocked();
        if (reason) return showError(reason, false);
        if (file.size === 0 || file.size >= 1.4 * 1024 * 1024 ||
            !(file.type ? /^(image\/png|image\/jpeg)$/.test(file.type) : /\.(png|jpe?g)$/i.test(file.name))) {
            showError('Choose a PNG or JPEG picture under 1.4 MiB.', false);
            return;
        }
        interaction.choosingImage = true;
        updateControls();
        let data;
        try {
            data = await new Promise((resolve, reject) => {
                const reader = new FileReader();
                reader.onload = () => resolve(reader.result.slice(reader.result.indexOf(',') + 1));
                reader.onerror = reader.onabort = reject;
                reader.readAsDataURL(file);
            });
        } catch {
            showError('The browser could not read this picture.', false);
        } finally {
            interaction.choosingImage = false;
            updateControls();
        }
        if (!data || slide !== model.deck?.slides[model.index]) return;
        if (!replacement) void runEdit({ kind: 'insertImage', data, ...position });
        else if (replacement.frame === selection.frame && pictureCurrent(replacement) && !drafts.picture)
            void runEdit({ kind: 'replaceImage', shape: replacement.shape.id, data });
    }

    canvas.addEventListener('dragover', event => {
        if (event.defaultPrevented || !event.dataTransfer?.types.includes('Files')) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = mayAuthor() ? 'copy' : 'none';
    });
    canvas.addEventListener('drop', event => {
        if (!event.defaultPrevented && event.dataTransfer) transferPicture(event, event.dataTransfer);
    });

    byId('insert-image').addEventListener('click', () => {
        pickedImage = { slide: model.deck.slides[model.index] };
        byId('image-file').click();
    });
    byId('image-file').addEventListener('cancel', () => { pickedImage = undefined; });
    byId('image-file').addEventListener('change', event => {
        const [file] = event.target.files;
        event.target.value = '';
        const target = pickedImage;
        pickedImage = undefined;
        if (target) void insertImage(file, target.slide, undefined, target.replacement);
    });
    for (const button of byId('picture-actions').querySelectorAll('button'))
        button.addEventListener('click', () => beginPictureEdit(button.id, selection.shape));
    pictureTools.addEventListener('keydown', pictureKey);
    pictureAlt.addEventListener('input', () => {
        updatePictureTools();
        updateDraftWarning();
    });
    byId('picture-reset').addEventListener('click', () => {
        if (!drafts.picture?.crop || !pictureCurrent(drafts.picture)) return;
        drafts.picture.crop = { ...noCrop };
        updatePictureTools();
        updateDraftWarning();
    });
    byId('picture-cancel').addEventListener('click', () => closePictureEdit(true));
    byId('picture-apply').addEventListener('click', applyPictureEdit);
    byId('picture-resume').addEventListener('click', () => {
        const draft = drafts.picture;
        if (!draft || draft.version !== model.version || model.deck.slides[draft.number] !== draft.slide || !mayAuthor()) return;
        if (model.index !== draft.number) selectSlide(draft.number);
        selectObject(draft.shape);
        (draft.layer?.querySelector('button') ?? pictureAlt).focus({ preventScroll: true });
    });
    stage.addEventListener('scroll', positionPictureTools, { passive: true });
    window.addEventListener('resize', positionPictureTools);
    if (typeof ResizeObserver === 'function') {
        const observer = new ResizeObserver(positionPictureTools);
        for (const node of [stage, canvas, pictureTools]) observer.observe(node);
    }

    return { pictureMenuItems, closePictureEdit, applyPictureEdit, updatePictureTools, transferPicture };
}
