import { cellAt } from './cell-range.js';
import {
    byId, canvas, duplicateObjectButton, fields, isFormatControl, objectActions, objects, rail,
    slideActions, stage, thumbnails,
} from './dom.js';
import { layout, layoutFrame, renderDrawing } from './drawing.js';
import { selectionBounds } from './geometry.js';
import { future, history, movableObjects, transformState, trimRestoreHistory } from './history.js';
import { refreshedIndex, refreshedShape, slideOrder } from './identity.js';
import { updateUnsupported } from './navigation.js';
import { prepareParagraphs, textSelection } from './paragraphs.js';
import { chartGraphic } from './render.js';
import { boundsKeys, insertion } from './shapes.js';
import { changed, model, saveState, selection, textDirty } from './state.js';
import { paragraphLabel } from './text.js';
import { thumbnailButton } from './thumbnails.js';

export function createRevisionInstaller({
    finder, objectEditor, renderer, selectSlide, tables, textEditor, thumbnailRail, updateControls,
}) {
    function useRevision(data) {
        model.peerRefreshPending = false;
        const token = typeof data.history === 'string' && data.history ? data.history : undefined;
        if (data.historyReset || model.historyToken && !token) trimRestoreHistory();
        model.historyToken = token;
        model.version = data.version;
        model.csrfToken = data.csrfToken;
        model.revisionImages = typeof data.imageDigest === 'string' && /^[A-Fa-f0-9]{64}$/.test(data.imageDigest) &&
            Array.isArray(data.deck.images) && data.deck.images.length
            ? { digest: data.imageDigest, urls: data.deck.images } : undefined;
        model.mergeScope = data.mergeScope;
        model.presenceScope = data.presenceScope;
        model.draftScope = data.draftScope;
        model.canWrite = data.canWrite;
        model.canEdit = data.canEdit && data.canWrite !== false && !data.deck.readOnly;
        if (model.deck !== data.deck) {
            model.deck.slideManagementReadOnly = data.deck.slideManagementReadOnly;
            data.deck.slides.forEach(({ sectionName, notes, canRenameSection }, i) => {
                const slide = model.deck.slides[i];
                slide.notes = notes;
                if (slide.sectionName === sectionName && slide.canRenameSection === canRenameSection) return;
                if (saveState.authoring?.edit?.kind === 'renameSection' && saveState.authoring.edit.slide === i)
                    saveState.authoring.interveningRevision = true;
                slide.sectionName = sectionName;
                slide.canRenameSection = canRenameSection;
                thumbnailRail.updateThumbnailSection(thumbnailButton(i), slide);
            });
        }
        byId('document-name').textContent = byId('document-name').title = data.name;
        document.title = data.name + ' · CellBridge';
    }

    function patchObjectEdit(data, edit) {
        const inserted = insertion.includes(edit?.kind);
        const moved = edit?.kind === 'moveObjects';
        const transformed = edit?.kind === 'transform';
        if ((!inserted && !moved && !transformed) || edit.slide !== model.index || model.presenting || !model.canEdit ||
            !data.canEdit || data.deck.readOnly || model.deck.width !== data.deck.width || model.deck.height !== data.deck.height ||
            model.deck.slides.length !== data.deck.slides.length) return false;

        const slide = model.deck.slides[model.index];
        const nextSlide = data.deck.slides[model.index];
        const affected = new Set(moved ? edit.positions.map(position => position.shape) : [edit.shape]);
        let addedAt = -1;
        if (inserted) {
            const ids = new Set(slide.shapes.map(shape => shape.id));
            addedAt = nextSlide.shapes.findIndex(shape => shape.id > 0 && !ids.has(shape.id));
            if (addedAt < 0) return false;
        }

        // Check the whole snapshot before changing the DOM. An unexpected server
        // change uses the full install, including permissions and object content.
        const updates = [];
        const imageUpdates = [];
        for (const [i, previous] of model.deck.slides.entries()) {
            const next = data.deck.slides[i];
            const added = i === model.index ? addedAt : -1;
            if (previous.slideId !== next.slideId || previous.background !== next.background ||
                JSON.stringify(previous.backgroundGradient) !== JSON.stringify(next.backgroundGradient) ||
                next.shapes.length !== previous.shapes.length + Number(added >= 0)) return false;
            for (const [number, shape] of previous.shapes.entries()) {
                const nextNumber = number + Number(added >= 0 && number >= added);
                const saved = next.shapes[nextNumber];
                // The server can insert before the virtual body placeholder. Its
                // paragraph label doesn't depend on its index in the slide.
                if (nextNumber !== number && (shape.id !== -2 || shape.paragraphs.length !== 1)) return false;
                const bounds = i === model.index && affected.has(shape.id) ? transformState(shape) : undefined;
                const image = shape.drawing?.image;
                const savedImage = saved.drawing?.image;
                const comparable = { ...saved, ...bounds };
                const remapped = image != null && savedImage != null && image !== savedImage;
                if (remapped) comparable.drawing = { ...saved.drawing, image };
                if (JSON.stringify(shape) !== JSON.stringify(comparable) ||
                    model.deck.images?.[image] !== data.deck.images?.[savedImage]) return false;
                if (bounds && boundsKeys.some(key => saved[key] !== bounds[key])) {
                    if (!objects.has(shape)) return false;
                    updates.push({ number, shape, saved });
                }
                if (remapped) imageUpdates.push([shape, saved.drawing]);
            }
        }

        const previous = model.deck;
        model.deck = data.deck;
        // Reuse the objects captured by canvas event listeners and text history.
        for (const [i, button] of [...rail.children].entries()) {
            const oldSlide = previous.slides[i];
            const newSlide = model.deck.slides[i];
            const thumbnail = thumbnails.get(button);
            thumbnail.slide = newSlide;
            if (oldSlide.sectionName !== newSlide.sectionName || oldSlide.canRenameSection !== newSlide.canRenameSection)
                thumbnailRail.updateThumbnailSection(button, newSlide);
            for (const [number, shape] of oldSlide.shapes.entries()) {
                const added = i === model.index && addedAt >= 0 && number >= addedAt;
                newSlide.shapes[number + Number(added)] = shape;
            }
        }
        const thumbnail = thumbnails.get(rail.children[model.index]);
        for (const { number, shape, saved } of updates) {
            // Keep the previous bounds available to recordAuthoring for Undo.
            slide.shapes[number] = { ...shape };
            const resized = shape.width !== saved.width || shape.height !== saved.height;
            Object.assign(shape, transformState(saved));
            for (const box of [objects.get(shape), thumbnail.preview.children[number]]) {
                if (!box) continue;
                layout(box, shape);
                if (resized && shape.chart) box.querySelector('.chart-graphic')?.replaceWith(chartGraphic(shape));
                else if (resized) box.querySelector('.shape-drawing')?.replaceWith(renderDrawing(shape, box === objects.get(shape)));
            }
        }
        for (const [shape, drawing] of imageUpdates) shape.drawing = drawing;
        // Moving one column of a comparison can change the left/right labels of both columns.
        if (updates.some(({ shape }) => ['Heading', 'Content'].includes(shape.placeholder))) {
            for (const [number, shape] of nextSlide.shapes.entries()) {
                if (!['Heading', 'Content'].includes(shape.placeholder)) continue;
                shape.paragraphs.forEach((paragraph, p) => fields.get(paragraph)?.setAttribute('aria-label',
                    paragraphLabel(nextSlide, shape, number, p, shape.placeholder)));
            }
        }

        useRevision(data);
        if (inserted) {
            const shape = nextSlide.shapes[addedAt];
            canvas.insertBefore(renderer.renderShape(nextSlide, shape, addedAt, false, new Set()), canvas.children[addedAt] ?? null);
            if (thumbnail.rendered) {
                thumbnail.preview.insertBefore(renderer.renderShape(nextSlide, shape, addedAt, true),
                    thumbnail.preview.children[addedAt] ?? null);
            }
            if (objects.has(shape)) objectEditor.selectObject(shape);
        } else if (moved) {
            const shapes = movableObjects(nextSlide, edit.positions.map(position => position.shape));
            if (shapes?.every(shape => objects.has(shape))) objectEditor.selectObjects(shapes);
        } else if (saveState.authoring?.replay) {
            const shape = nextSlide.shapes.find(shape => shape.id === edit.shape);
            if (objects.has(shape)) objectEditor.selectObject(shape);
        }
        if (selection.frame) layoutFrame(selection.shape ?? selectionBounds(selection.objects));
        updateUnsupported(nextSlide);
        return true;
    }

    function thumbnailImageRemaps(shapes, nextShapes, images, nextImages) {
        if (shapes.length !== nextShapes.length) return;
        const remaps = [];
        for (const [number, shape] of shapes.entries()) {
            const saved = nextShapes[number];
            const image = shape.drawing?.image;
            const nextImage = saved.drawing?.image;
            // Slide order can change the indexes assigned to identical pictures.
            const remapped = image != null && nextImage != null && image !== nextImage;
            const comparable = remapped ? { ...saved, drawing: { ...saved.drawing, image } } : saved;
            if (images?.[image] !== nextImages?.[nextImage] || JSON.stringify(shape) !== JSON.stringify(comparable)) return;
            if (remapped) remaps.push([shape, saved.drawing]);
        }
        return remaps;
    }

    function patchSlideThumbnails(data, edit) {
        const moving = edit?.kind === 'slideMove';
        if (!moving && edit?.kind !== 'slideInsert' && edit?.kind !== 'slideDuplicate') return false;
        if (model.presenting || !model.canEdit || !data.canEdit || model.canWrite !== data.canWrite || model.presenceScope !== data.presenceScope ||
            data.version === model.version || textDirty()) return false;

        const { slides, images, ...settings } = model.deck;
        const { slides: nextSlides, images: nextImages, ...nextSettings } = data.deck;
        if (JSON.stringify(settings) !== JSON.stringify(nextSettings) ||
            nextSlides.length !== slides.length + Number(!moving) || !slideOrder(slides) || !slideOrder(nextSlides)) return false;
        if (images !== nextImages) {
            if ((images != null && !Array.isArray(images)) || (nextImages != null && !Array.isArray(nextImages))) return false;
            const sources = (images ?? []).slice().sort();
            const nextSources = (nextImages ?? []).slice().sort();
            if (sources.length !== nextSources.length || sources.some((source, i) => source !== nextSources[i])) return false;
        }

        const source = edit.slide;
        const target = moving ? edit.target : source + 1;
        if (!slides[source] || !nextSlides[target]) return false;
        const buttons = [...rail.children];
        const moved = moving ? buttons.splice(source, 1)[0] : undefined;
        buttons.splice(target, 0, moved);
        const imageUpdates = [];
        for (const [i, nextSlide] of nextSlides.entries()) {
            if (!moving && i === target) continue;
            const previous = thumbnails.get(buttons[i])?.slide;
            if (!previous) return false;
            const { shapes, sectionName, ...content } = previous;
            const { shapes: nextShapes, sectionName: nextSection, ...nextContent } = nextSlide;
            if (JSON.stringify(content) !== JSON.stringify(nextContent)) return false;
            const remaps = thumbnailImageRemaps(shapes, nextShapes, images, nextImages);
            if (!remaps) return false;
            imageUpdates.push(...remaps);
        }

        // Keep the shapes and paragraphs captured by preview and canvas events.
        model.deck = data.deck;
        thumbnailRail.clearThumbnailDrag();
        if (moving) rail.insertBefore(moved, rail.children[target + Number(source < target)] ?? null);
        else thumbnailRail.addThumbnail(nextSlides[target], target);
        for (const [number, button] of buttons.entries()) {
            if (!button) continue;
            const slide = nextSlides[number];
            slide.shapes = thumbnails.get(button).slide.shapes;
            thumbnailRail.replaceThumbnailSlide(button, slide, number);
        }
        for (const [shape, drawing] of imageUpdates) shape.drawing = drawing;
        return true;
    }

    function patchRestoreThumbnails(data) {
        if (model.presenting || !model.canEdit || !data.canEdit || model.canWrite !== data.canWrite ||
            model.presenceScope !== data.presenceScope || textDirty()) return false;
        const { slides, images, ...settings } = model.deck;
        const { slides: nextSlides, images: nextImages, ...nextSettings } = data.deck;
        const buttons = [...rail.children];
        const nextOrder = slideOrder(nextSlides);
        if (JSON.stringify(settings) !== JSON.stringify(nextSettings) ||
            (images != null && !Array.isArray(images)) || (nextImages != null && !Array.isArray(nextImages)) ||
            buttons.length !== slides.length || !slideOrder(slides) || !nextOrder ||
            slides.some((slide, i) => thumbnails.get(buttons[i])?.slide !== slide)) return false;

        const bySlideId = new Map(slides.map((slide, i) => [slide.slideId, buttons[i]]));
        const nextIds = new Set(nextOrder.map(slide => slide.slideId));
        model.deck = data.deck;
        thumbnailRail.clearThumbnailDrag();
        for (const [slideId, button] of bySlideId) {
            if (!nextIds.has(slideId)) thumbnailRail.removeThumbnail(button);
        }
        for (const [i, slide] of nextSlides.entries()) {
            const button = bySlideId.get(slide.slideId);
            if (!button) {
                thumbnailRail.addThumbnail(slide, i);
                continue;
            }

            // Notes and section labels update outside the canvas and preview.
            const { shapes: oldShapes, notes: oldNotes, sectionName: oldSection, canRenameSection: oldRename, ...previous } =
                thumbnails.get(button).slide;
            const { shapes, notes, sectionName, canRenameSection, ...current } = slide;
            if (JSON.stringify(previous) === JSON.stringify(current)) {
                const remaps = thumbnailImageRemaps(oldShapes, shapes, images, nextImages);
                if (remaps) {
                    slide.shapes = oldShapes;
                    for (const [shape, drawing] of remaps) shape.drawing = drawing;
                }
            }
            if (rail.children[i] !== button) rail.insertBefore(button, rail.children[i] ?? null);
            thumbnailRail.replaceThumbnailSlide(button, slide, i);
        }
        return true;
    }

    function install(data, edit, copiedShape) {
        data.deck.slides.forEach(prepareParagraphs);
        if (patchObjectEdit(data, edit)) {
            changed.clear();
            saveState.failure = null;
            saveState.autosaved = false;
            finder.refreshFind();
            updateControls();
            byId('notice').hidden = true;
            return;
        }
        const previousIndex = model.index;
        const previousSlides = model.deck?.slides;
        const previousSlide = previousSlides?.[previousIndex];
        const active = document.activeElement;
        const previousObject = selection.shape;
        const previousObjects = selection.objects;
        const focusedObject = previousObjects.find(shape => objects.get(shape) === active);
        const previousCell = selection.cell;
        const previousAnchor = selection.anchor;
        const handle = selection.frame?.contains(active) ? active.dataset.handle : undefined;
        const objectFocused = objects.get(previousObject) === active || Boolean(active.closest('td[data-row]'));
        const thumbnail = [...rail.children].indexOf(active);
        const previousField = fields.get(selection.paragraph);
        const shape = previousField && previousSlide?.shapes.find(shape => shape.paragraphs.includes(selection.paragraph));
        const scroll = [rail, stage].map(element => [element, element.scrollLeft, element.scrollTop]);
        const paragraphIndex = shape?.paragraphs.indexOf(selection.paragraph);
        const textSelectionRange = shape && textSelection(previousField);
        const fieldScroll = shape && { scrollLeft: previousField.scrollLeft, scrollTop: previousField.scrollTop };
        const box = shape && previousField.closest('.shape-text');
        const boxScroll = box && { scrollLeft: box.scrollLeft, scrollTop: box.scrollTop };

        const keepThumbnails = edit?.kind === 'restore' ? patchRestoreThumbnails(data) : patchSlideThumbnails(data, edit);
        if (!keepThumbnails) model.deck = data.deck;
        useRevision(data);
        changed.clear();
        if (!edit) history.length = future.length = 0;
        saveState.failure = null;
        saveState.autosaved = false;
        document.body.style.setProperty('--ratio', model.deck.width / model.deck.height);
        if (!keepThumbnails) {
            thumbnailRail.clearThumbnails();
            model.deck.slides.forEach(thumbnailRail.addThumbnail);
        }
        const nextIndex = refreshedIndex(previousSlide, previousIndex, model.deck.slides);
        const insertedSlide = edit?.kind === 'slideInsert' || edit?.kind === 'slideDuplicate';
        const restoreSlide = edit?.kind === 'restore' && edit.target != null;
        const target = restoreSlide ? edit.target : insertedSlide ? Math.min(edit.slide + 1, model.deck.slides.length - 1) :
            edit?.kind === 'slideMove' ? edit.target : ['transform', 'moveObjects'].includes(edit?.kind) ? edit.slide :
                nextIndex < 0 ? previousIndex : nextIndex;
        const keepCanvas = keepThumbnails && target === nextIndex &&
            (edit.kind === 'slideMove' ||
                edit.kind === 'restore' && previousSlide != null && previousSlide.shapes === model.deck.slides[target]?.shapes);
        selectSlide(target, false, { keepCanvas, keepThumbnails });
        finder.refreshFind();
        updateControls();
        byId('notice').hidden = true;

        if (!keepCanvas && shape && !insertedSlide) {
            const nextShape = refreshedShape(previousSlide, model.deck.slides[nextIndex], shape);
            const paragraph = nextShape?.paragraphs[paragraphIndex];
            const field = fields.get(paragraph);
            const focusedTool = isFormatControl(active);
            if (field) {
                textEditor.selectParagraph(paragraph);
                if (active === previousField) field.focus({ preventScroll: true });
                else if (focusedTool) active.focus({ preventScroll: true });
                field.setSelectionRange(...textSelectionRange);
                Object.assign(field, fieldScroll);
                Object.assign(field.closest('.shape-text'), boxScroll);
            } else if (!canvas.hidden && (active === previousField || focusedTool)) canvas.focus({ preventScroll: true });
        }
        const newSlide = model.deck.slides[model.index];
        const restoreObjects = !copiedShape && !keepCanvas && newSlide && previousSlide && !insertedSlide &&
            edit?.kind !== 'slideDelete' && model.index === nextIndex;
        if (restoreObjects) {
            const added = (insertion.includes(edit?.kind) || edit?.addedObject) &&
                newSlide.shapes.find(shape => !previousSlide.shapes.some(previous => previous.id === shape.id));
            const object = added || previousObject && refreshedShape(previousSlide, newSlide, previousObject);
            if (objects.has(object)) {
                objectEditor.selectObject(object);
                if (object.table?.canEdit && !added) {
                    if (previousCell) {
                        const row = edit?.kind === 'tableMerge' ? edit.row : previousCell.gridRow;
                        const column = edit?.kind === 'tableMerge' ? edit.column : previousCell.gridColumn;
                        const formattingEdit = saveState.authoring?.replay?.action.edit ?? edit?.kind;
                        const preserveRange = previousAnchor && ['tableTextFormat', 'tableFill'].includes(formattingEdit);
                        if (preserveRange) selection.anchor = cellAt(previousAnchor.row, previousAnchor.column);
                        tables.selectCell(Math.min(row, object.table.rows.length - 1), Math.min(column, object.table.columns.length - 1),
                            preserveRange);
                    } else tables.clearCellSelection();
                }
                if (handle) {
                    // The save keeps controls disabled until the request finishes.
                    if (saveState.authoring) saveState.authoring.focusHandle = handle;
                    else selection.frame.querySelector(`[data-handle="${handle}"]`)?.focus({ preventScroll: true });
                } else if (objectFocused) {
                    const cell = selection.cell && objects.get(object).querySelector(`[data-row="${selection.cell.row}"][data-column="${selection.cell.column}"]`);
                    (cell || objects.get(object)).focus({ preventScroll: true });
                }
            } else if (objectFocused || handle) canvas.focus({ preventScroll: true });
        }
        if (saveState.authoring?.replay && edit?.kind === 'transform') {
            const object = newSlide?.shapes.find(shape => shape.id === edit.shape);
            if (objects.has(object)) objectEditor.selectObject(object);
        }
        if (edit?.kind === 'moveObjects' || restoreObjects && previousObjects.length > 1) {
            const ids = edit?.positions?.map(position => position.shape) ?? previousObjects.map(shape => shape.id);
            const restored = movableObjects(newSlide, ids);
            if (restored?.every(shape => objects.has(shape))) {
                objectEditor.selectObjects(restored);
                if (handle === 'move') {
                    if (saveState.authoring) saveState.authoring.focusHandle = handle;
                    else selection.frame.querySelector('[data-handle="move"]').focus({ preventScroll: true });
                } else if (focusedObject) {
                    const focused = restored.find(shape => shape.id === focusedObject.id) ?? restored[0];
                    objects.get(focused).focus({ preventScroll: true });
                }
            } else if (focusedObject || handle) canvas.focus({ preventScroll: true });
        }
        if (thumbnail >= 0) {
            const nextThumbnail = insertedSlide || restoreSlide ? model.index : refreshedIndex(previousSlides?.[thumbnail], thumbnail, model.deck.slides);
            (rail.children[nextThumbnail] ?? rail.children[model.index])?.focus({ preventScroll: true });
        }
        if (objects.has(copiedShape)) {
            objectEditor.selectObject(copiedShape);
            if (active === document.body || active === objectActions || active === duplicateObjectButton || active === slideActions ||
                thumbnail >= 0 || objectFocused || handle || active === canvas)
                objects.get(copiedShape).focus({ preventScroll: true });
        }
        for (const [element, left, top] of scroll) {
            element.scrollLeft = left;
            element.scrollTop = top;
        }
        if (!previousSlide || model.index !== previousIndex || insertedSlide || edit?.kind === 'slideMove' ||
            edit?.kind === 'slideDelete' || previousSlide.slideId !== model.deck.slides[model.index]?.slideId) thumbnailRail.revealThumbnail();
    }

    return { useRevision, install };
}
