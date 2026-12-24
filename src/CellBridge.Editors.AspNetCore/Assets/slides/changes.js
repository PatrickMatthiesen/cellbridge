import { canvas, fields, objects, thumbnails } from './dom.js';
import { layout, layoutTextBox } from './drawing.js';
import { updateFormatControls } from './formatting.js';
import { future, history } from './history.js';
import { sameGroupPath, sameShape } from './identity.js';
import {
    editableSize, effectiveFormat, formatChanged, formatKeys, isMixedProperty, trackChange,
} from './paragraphs.js';
import { duplicateShapeIds } from './shapes.js';
import { changed, interaction, model, saveState, selection } from './state.js';
import { thumbnailButton } from './thumbnails.js';

export function createTextChanges({ finder, objectEditor, renderer, textEditor }) {
    function pendingChanges() {
        const changes = [];
        let initial;
        model.deck.slides.forEach(({ shapes }, slide) => {
            for (const shape of shapes) {
                shape.paragraphs.forEach((p, paragraph) => {
                    if (!changed.has(p)) return;
                    const change = { slide, shape: shape.id, paragraph, text: p.text };
                    if (p.initial && shape.canAddText === true) {
                        initial ??= { ...change, initial: p };
                        return;
                    }
                    const keys = formatKeys.filter(key => formatChanged(p, key));
                    if (keys.length) change.format = Object.fromEntries(keys.map(key => [key, p.format[key]]));
                    changes.push(change);
                });
            }
        });
        // Save ordinary edits before a structural edit takes its Undo snapshot.
        return changes.length || !initial ? changes : [initial];
    }

    function mergeRemote(fresh, sent) {
        // Materializing a placeholder changes package structure.
        if (sent.some(change => change.shape <= 0) || fresh.slides.length !== model.deck.slides.length ||
            model.deck.width !== fresh.width || model.deck.height !== fresh.height) return false;
        const images = model.deck.images ?? [], remoteImages = fresh.images ?? [];
        if (images.length !== remoteImages.length || images.some((image, i) => image !== remoteImages[i])) return false;

        const address = (slide, shape, paragraph) => `${slide}/${shape}/${paragraph}`;
        const sentTargets = new Set(sent.map(change => address(change.slide, change.shape, change.paragraph)));
        const updates = new Map();
        for (const [slide, local] of model.deck.slides.entries()) {
            const remote = fresh.slides[slide];
            if (local.slideId !== remote.slideId || local.sectionName !== remote.sectionName ||
                local.canRenameSection !== remote.canRenameSection ||
                local.hasUnsupportedContent !== remote.hasUnsupportedContent || local.background !== remote.background ||
                JSON.stringify(local.backgroundGradient) !== JSON.stringify(remote.backgroundGradient) ||
                local.shapes.length !== remote.shapes.length ||
                new Set(local.shapes.map(shape => shape.id)).size !== local.shapes.length) return false;
            for (const [shapeIndex, shape] of local.shapes.entries()) {
                const next = remote.shapes[shapeIndex];
                if (!sameShape(shape, next)) return false;

                // Paragraphs have no stable IDs. Equal text can mask a move to a different index.
                const savedTextCounts = new Map();
                for (const { saved } of shape.paragraphs) {
                    savedTextCounts.set(saved, (savedTextCounts.get(saved) ?? 0) + 1);
                }
                let hasLocalTarget = false;
                let hasPossibleMove = false;
                for (const [p, paragraph] of shape.paragraphs.entries()) {
                    // This includes edits made while the first POST or the GET was in flight.
                    const field = fields.get(paragraph);
                    const localTarget = changed.has(paragraph) || sentTargets.has(address(slide, shape.id, p)) ||
                        (field && (field === interaction.composingField || field.value !== paragraph.text));
                    if (localTarget) {
                        if (shape.id <= 0 || savedTextCounts.get(paragraph.saved) > 1) return false;
                        hasLocalTarget = true;
                    }
                    const remoteParagraph = next.paragraphs[p];
                    const { text, mixed, formatFingerprint, typeface } = remoteParagraph;
                    const nextFormat = effectiveFormat(next, remoteParagraph.format);
                    if (text === paragraph.saved && Boolean(mixed) === Boolean(paragraph.mixed) &&
                        (formatFingerprint ?? null) === (paragraph.formatFingerprint ?? null) && typeface === paragraph.typeface &&
                        formatKeys.every(key => nextFormat[key] === paragraph.savedFormat[key])) continue;
                    if (localTarget) return false;
                    if (text !== paragraph.saved && savedTextCounts.has(text)) hasPossibleMove = true;
                    updates.set(paragraph, { ...remoteParagraph, format: nextFormat });
                }
                if (hasLocalTarget && hasPossibleMove) return false;
            }
        }

        // Drop history that could overwrite remote edits.
        for (const stack of [history, future]) {
            for (let i = stack.length - 1; i >= 0; i--) {
                if (updates.has(stack[i].paragraph)) stack.splice(i, 1);
            }
        }
        interaction.typing = null;
        for (const [paragraph, { text, format, mixed, mixedProperties, formatFingerprint, typeface }] of updates) {
            const textChanged = text !== paragraph.text;
            paragraph.saved = text;
            paragraph.savedFormat = format;
            paragraph.format = { ...format };
            paragraph.mixed = mixed;
            paragraph.mixedProperties = mixedProperties;
            paragraph.formatFingerprint = formatFingerprint;
            paragraph.typeface = typeface;
            textEditor.setText(paragraph, text);
            textEditor.updateParagraphStyle(paragraph);
            const field = fields.get(paragraph);
            if (field && textChanged) field.value = text;
        }
        if (updates.size) finder.refreshFind();
        updateFormatControls();
        if (model.presenting && updates.size) renderer.render(canvas, model.deck.slides[model.index], false);
        return true;
    }

    // The POST response is a fresh read of the saved package. Keep local paragraph
    // objects and focused fields alive so history, selection and later edits survive.
    function rebase(saved, changes) {
        const mismatch = () => Object.assign(new Error('The saved slide layout changed.'), { status: 409 });
        if (saved.slides.length !== model.deck.slides.length || saved.slides.some(({ slideId }, i) => {
            const existing = model.deck.slides[i]?.slideId;
            return existing != null && existing !== slideId;
        })) throw mismatch();
        const updates = new Map();
        for (const change of changes) {
            const local = model.deck.slides[change.slide].shapes;
            const number = local.findIndex(s => s.id === change.shape);
            const shape = local[number];
            if (!updates.has(shape)) {
                const shapes = saved.slides[change.slide].shapes;
                let result;
                if (change.shape < 0) {
                    // Materialized placeholders receive real shape IDs.
                    const created = shapes.filter(s => s.id > 0 && !local.some(old => old.id === s.id));
                    created.sort((a, b) => a.y - b.y);
                    result = created.find(s => s.role === change.shape) ??
                        (change.shape === -1 ? created[0] : created.at(-1));
                } else {
                    const matches = shapes.filter(s => s.id === change.shape);
                    if (matches.length === 1 && sameGroupPath(shape, matches[0])) result = matches[0];
                }
                if (!result || result.paragraphs.length !== shape.paragraphs.length) throw mismatch();
                updates.set(shape, { number, result, slide: change.slide, sent: new Map() });
            }
            const { result, sent } = updates.get(shape);
            const paragraph = result.paragraphs[change.paragraph];
            if (paragraph?.text !== change.text) throw mismatch();
            if (change.initial && (result.canAddText || paragraph.readOnly)) throw mismatch();
            const format = effectiveFormat(result, paragraph.format);
            if (Object.entries(change.format ?? {}).some(([key, value]) =>
                !(key === 'fontFamily' && value === '') && format[key] !== value)) {
                throw Object.assign(new Error('The saved paragraph formatting changed.'), { status: 409 });
            }
            sent.set(change.paragraph, change);
        }
        const previewShapes = interaction.gesture?.shapes ?? saveState.authoring?.dragged;
        for (const [shape, { number, result, slide, sent }] of updates) {
            const materialized = shape.id < 0 && result.id > 0;
            const addedText = sent.get(0)?.initial;
            // False capabilities are omitted by the server.
            delete shape.canAddText;
            delete shape.canEditTextBox;
            Object.assign(shape, result, { paragraphs: shape.paragraphs });
            const miniature = thumbnails.get(thumbnailButton(slide))?.preview.children[number];
            if (miniature) layout(miniature, shape);
            if (slide === model.index && !previewShapes?.includes(shape)) layout(canvas.children[number], shape);
            if (addedText) {
                delete addedText.initial;
                const box = objects.get(shape);
                box?.removeAttribute('title');
                for (const element of [box, miniature]) {
                    const text = element?.querySelector('.shape-text');
                    if (text) layoutTextBox(text, shape);
                }
            }
            if (materialized && slide === model.index && model.canEdit && !model.presenting) {
                objectEditor.attachObject(canvas.children[number], shape, duplicateShapeIds(saved.slides[slide]), number);
                if (objects.has(shape) && shape.paragraphs.includes(selection.paragraph)) objectEditor.selectObject(shape);
            }
            shape.paragraphs.forEach((paragraph, p) => {
                const change = sent.get(p);
                const remote = result.paragraphs[p];
                const format = effectiveFormat(shape, remote.format);
                for (const key of formatKeys) {
                    const posted = change?.format?.[key];
                    if (paragraph.format[key] === (posted ?? paragraph.savedFormat[key]) &&
                        (posted !== undefined || !paragraph.forceFormat.has(key))) {
                        paragraph.format[key] = format[key];
                        paragraph.forceFormat.delete(key);
                    }
                }
                paragraph.saved = change?.text ?? paragraph.saved;
                paragraph.savedFormat = format;
                paragraph.mixed = remote.mixed;
                paragraph.mixedProperties = remote.mixedProperties;
                paragraph.formatFingerprint = remote.formatFingerprint;
                paragraph.typeface = remote.typeface;
                for (const key of paragraph.forceFormat) {
                    if (!isMixedProperty(paragraph, key)) paragraph.forceFormat.delete(key);
                }
                trackChange(paragraph);
                textEditor.updateParagraphStyle(paragraph);
            });
        }
        if (model.presenting && updates.size) renderer.render(canvas, model.deck.slides[model.index], false);
        updateFormatControls();
        saved.slides.forEach(({ slideId }, i) => {
            if (slideId != null) model.deck.slides[i].slideId = slideId;
        });
        // Replacing an out-of-range font size ends the earlier history.
        const barrier = history.findLastIndex(action => action.key === 'fontSize' && !editableSize(action.before) &&
            action.paragraph.savedFormat.fontSize !== action.before);
        if (barrier >= 0) history.splice(0, barrier + 1);
    }

    return { pendingChanges, mergeRemote, rebase };
}
