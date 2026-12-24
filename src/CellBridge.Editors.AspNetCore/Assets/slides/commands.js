import {
    addTextButton, alignObjects, byId, canvas, changeLayoutButton, duplicateObjectButton,
    duplicateSlideButton, fields, findButton, formatReason, formatTools, layoutButton, lineStyleButton,
    linkButton, newSlideButton, notesField, notesToggle, objectActions, objects, presentButton, rail,
    tableEditCell, tableHeight, tableTools, tableToolsButton, tableWidth, textTools, textToolsButton,
} from './dom.js';
import { canRenameSection, mayAuthor, slideActionAvailable } from './guards.js';
import { lineTypes } from './insert.js';
import { commandModifier } from './menus.js';
import { session } from './session.js';
import {
    canAddShapeText, canChangeTableLayout, canCopyObject, canDeleteObject, canEditGradient, canEditObjectBounds,
    canEditPicture, canStyleOutline, canTransform,
} from './shapes.js';
import { slideLayouts } from './slide-commands.js';
import { interaction, model, saveState, selection } from './state.js';
import { paletteActions } from './themes.js';

export function bindCommands({
    dialogs, gestures, objectClipboard, objectCommands, pictures, runEdit, selectSlide, shapePaint, slideMenu,
    thumbnailRail,
}) {
    function slideCommandReason(node) {
        if (!node.disabled) return;
        if (!model.deck) return 'Load a presentation first.';
        if (node === byId('save') && session.saveBlock) return session.saveBlock;
        if (saveState.authoring) return 'Wait for the save to finish.';
        if (!model.deck.slides.length && ![newSlideButton, layoutButton].includes(node)) return 'Add a slide first.';
        if (!model.canEdit) return 'This presentation is read-only.';
        if (!mayAuthor()) return 'Editing is temporarily unavailable.';
        if (node.id === 'theme-colors') return 'This presentation has no editable theme colors.';
        if (node === linkButton) return 'Select one editable text box, shape or picture that supports hyperlinks.';
        if ([newSlideButton, layoutButton, changeLayoutButton, duplicateSlideButton].includes(node)) {
            if (model.deck.slideManagementReadOnly) return 'Slide management is read-only in this presentation.';
            if (node === changeLayoutButton) return node.title;
            return 'Presentations can have up to 256 slides.';
        }
        if (node === tableToolsButton || tableTools.contains(node)) {
            if (!selection.cell) return 'Select an editable table cell.';
            if (!canChangeTableLayout(selection.shape)) return byId('table-text-only').textContent;
            return node.title || undefined;
        }
        if (selection.cell && node.dataset.list) return 'Lists are unavailable in table cells.';
        if (node === textToolsButton || textTools.contains(node)) return 'Select editable text or a shape with text.';
        if (formatTools.contains(node)) return formatReason.textContent;
        if (node === objectActions || node === alignObjects || node === duplicateObjectButton) return node.title;
        if (node.dataset.slidePaint) return 'Select an editable shape.';
    }

    function slideTitle(slide) {
        const title = slide.shapes.find(shape => shape.placeholder === 'Title' || shape.role === -1 || shape.id === -1);
        const firstText = shape => shape?.paragraphs.find(paragraph => paragraph.text.trim())?.text;
        const text = firstText(title) ?? firstText(slide.shapes.find(firstText));
        return text?.trim().slice(0, 120).replace(/\s+/g, ' ');
    }

    function slideNavigation(slide, number) {
        const title = slideTitle(slide);
        const label = 'Slide ' + (number + 1);
        return {
            id: 'slide-' + (slide.slideId ?? 'index-' + number), navigate: true, icon: 'slide',
            label: title ? label + ' · ' + title : label, description: slide.sectionName,
            aliases: `go to ${label} jump to page ${number + 1} ${slide.sectionName ? 'section ' + slide.sectionName : ''}`,
            disabled: Boolean(saveState.authoring), reason: saveState.authoring ? 'Wait for the save to finish.' : undefined,
            run: () => {
                if (saveState.authoring || model.presenting || interaction.composingField || notesField.compositionSlide != null ||
                    model.deck.slides[number] !== slide || number === model.index) return;
                selectSlide(number);
                if (document.activeElement === document.body) rail.children[number].focus({ preventScroll: true });
            },
        };
    }

    function objectPaletteCommands(items, shape) {
        const box = objects.get(shape);
        const onObject = run => (...args) => {
            if (selection.shape === shape && box.isConnected && mayAuthor()) run(...args);
        };
        items.push(...pictures.pictureMenuItems(shape, onObject), ...objectCommands.flipMenuItems(shape, onObject));
        if (canEditGradient(shape)) items.push({ id: 'shape-gradient', label: 'Gradient fill',
            aliases: 'linear shape color stops opacity', icon: 'shape', submenu: true,
            run: onObject(() => shapePaint.openPaintTools('shapeFill', shape, box, true)) });
        const field = fields.get(selection.paragraph) ?? box.querySelector('textarea:not([readonly])');
        if (field && !canAddShapeText(shape)) items.push({ id: 'edit-object-text', label: 'Edit object text', aliases: 'shape text box',
            icon: 'edit', run: onObject(() => field.focus({ preventScroll: true })) });
        if (shape.chart) items.push({ id: 'chart-data', label: 'Chart data', aliases: 'edit graph values labels series names categories',
            icon: 'table', submenu: true, run: onObject(() => box.querySelector('.slide-chart-data').click()) });
        if (canEditObjectBounds(shape)) items.push({
            ...objectCommands.boundsMenuItem(onObject(() => dialogs.openObjectBoundsEditor(shape))),
            id: 'object-bounds', aliases: 'resize move object shape width height coordinates', submenu: true,
        });
        if (canTransform(shape, 'rotate')) items.push({ id: 'rotate-object', label: 'Rotate object 90° clockwise',
            aliases: 'turn shape right', icon: 'shape', run: onObject(() => gestures.turnObject(shape, 90)) });
        if (canCopyObject(shape)) {
            const reason = objectClipboard.copyObjectReason(shape);
            items.push({ id: 'copy-object', label: 'Copy object', aliases: 'copy shape to another slide',
                icon: 'copy', shortcut: commandModifier + 'c', disabled: Boolean(reason), reason,
                run: onObject(() => objectClipboard.copyObjectToClipboard(shape)) });
        }
        if (canDeleteObject()) {
            for (const item of objectCommands.arrangeMenuItems(onObject(objectCommands.objectAction))) {
                items.push({ ...item, aliases: item.destructive ? 'remove shape' : 'arrange object layer order' });
            }
        }
    }

    document.addEventListener('editorcommands', ({ detail }) => {
        const { items, suggested, origin } = detail;
        detail.reason = slideCommandReason;
        if (!model.deck || model.presenting) return;
        const slide = model.deck.slides[model.index];
        items.push(...model.deck.slides.map(slideNavigation));
        if (!mayAuthor()) {
            suggested.push(presentButton, findButton, notesToggle, 'zoom', 'download-copy');
            return;
        }
        for (const [type, name] of slideLayouts) {
            if (!layoutButton.disabled) items.push({ id: 'insert-layout-' + type, label: 'New slide · ' + name,
                aliases: 'insert slide with layout', icon: 'plus', run: () => slideMenu.applySlideLayout(type, false, slide) });
            if (!changeLayoutButton.disabled) items.push({ id: 'change-layout-' + type, label: 'Change slide layout · ' + name,
                aliases: 'apply layout to current slide', icon: 'slide', run: () => slideMenu.applySlideLayout(type, true, slide) });
        }
        if (!slide) {
            suggested.push(newSlideButton, layoutButton);
            return;
        }
        for (const palette of paletteActions(runEdit)) {
            items.push({ id: palette.id, label: 'Theme colors · ' + palette.label, icon: 'slide',
                aliases: 'palette accents design theme colours', disabled: palette.current,
                reason: palette.title, run: palette.run });
        }
        if (canRenameSection(slide)) items.push({
            id: 'rename-section', label: 'Rename section', description: slide.sectionName, icon: 'slide',
            run: () => { if (model.deck.slides[model.index] === slide) thumbnailRail.renameSection(rail.children[model.index]); },
        });
        for (const [kind, aliases] of [['append', 'insert new slide at end'], ['earlier', 'move slide up'], ['later', 'move slide down']]) {
            if (slideActionAvailable(kind)) items.push({ id: 'slide-' + kind, icon: kind === 'append' ? 'plus' : 'arrow',
                aliases, ...slideMenu.slideMenuItem(kind, () => { if (model.deck.slides[model.index] === slide) slideMenu.slideAction(kind); }) });
        }
        items.push({
            id: 'delete-slide', icon: 'slide', aliases: 'remove slide',
            ...slideMenu.slideMenuItem('slideDelete', () => {
                if (model.deck.slides[model.index] === slide) slideMenu.slideAction('slideDelete');
            }),
            reason: model.deck.slideManagementReadOnly ? 'Slide management is read-only in this presentation.' : 'Keep at least one slide.',
        });
        for (const [type, label] of lineTypes) {
            items.push({ id: 'insert-' + type, label: 'Insert ' + label.toLowerCase(), aliases: 'shape line connector',
                icon: 'shape', run: () => {
                    if (model.deck.slides[model.index] === slide) void runEdit({ kind: 'insertShape', type });
                } });
        }
        const paste = objectClipboard.pasteCommand(slide);
        if (paste) items.push(paste);
        if (selection.shape) objectPaletteCommands(items, selection.shape);
        if (!alignObjects.disabled) items.push(...objectCommands.alignMenuItems('Align objects'));
        if (origin === notesField.element || rail.contains(origin) || !selection.objects.length && !selection.paragraph) {
            suggested.push(duplicateSlideButton, newSlideButton, changeLayoutButton, notesToggle, presentButton, 'insert-text-box');
        } else if (selection.cell) {
            suggested.push(tableEditCell, tableToolsButton, 'bold', 'font-size', 'text-color',
                'table-fill', tableHeight, tableWidth, duplicateObjectButton);
        } else if (selection.objects.length > 1) {
            suggested.push(alignObjects, 'align-left', 'align-center', 'align-middle', 'align-top');
        } else if (canStyleOutline(selection.shape) && !selection.paragraph) {
            suggested.push(lineStyleButton, 'slidePaint-shapeOutline', 'object-bounds', duplicateObjectButton);
        } else if (canEditPicture(selection.shape)) {
            suggested.push('replace-image', 'picture-crop', 'picture-alt', 'object-bounds', duplicateObjectButton);
        } else if (selection.paragraph) {
            suggested.push('bold', 'font-size', 'text-color', textToolsButton, 'character-spacing', 'bullets', duplicateObjectButton, 'object-bounds');
        } else {
            if (!addTextButton.disabled) suggested.push(addTextButton);
            if (!textToolsButton.disabled) suggested.push(textToolsButton);
            suggested.push('chart-data', 'edit-object-text', duplicateObjectButton, 'object-bounds', 'copy-object', objectActions);
        }
        if (!linkButton.disabled && canvas.contains(origin)) suggested.push(linkButton);
    });
}
