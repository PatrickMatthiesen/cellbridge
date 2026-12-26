import { cellInRange, rangeForCells } from './cell-range.js';
import { outlineStyleLabel } from './dialogs.js';
import {
    addTextButton, alignObjects, byId, canvas, duplicateObjectButton, lineStyleButton, objectActions, objects, rail,
    textToolsButton,
} from './dom.js';
import { canOpenSlidePanel, canRenameSection, mayAuthor, objectCommandBlocked } from './guards.js';
import { bindToolbarMenu, isContextMenuKey, menuIcon } from './menus.js';
import { paintChoices } from './paint.js';
import {
    canAddShapeText, canArrange, canChangeTableLayout, canDeleteObject, canEditGradient, canEditObjectBounds, canFlip, canPaint,
    canStyleLine, canStyleOutline, canStyleShape,
} from './shapes.js';
import { interaction, model, selection } from './state.js';
import { objectMessage } from './status.js';

export function createObjectCommands({
    cellEditor, dialogs, gestures, objectClipboard, pictures, runEdit, selectObject, shapePaint, tables, textEditor,
    thumbnailRail,
}) {
    function objectAction(kind) {
        if (!(kind === 'deleteObject' ? canDeleteObject() : canArrange())) return;
        void runEdit({ kind: kind === 'deleteObject' && selection.shape.table ? 'tableDelete' : kind, shape: selection.shape.id });
    }

    function paintMenuItem(kind, onTarget, shape) {
        return { label: paintChoices[kind][0] + '…', title: paintChoices[kind][0],
            icon: menuIcon(kind === 'shapeOutline' ? 'M4 4h16v16H4zM8 8h8v8H8z' :
                'M3 12l9-9 8 8-9 9zM5 12h13M6 3l7 7M20 15q-4 5 0 6 4-1 0-6z'),
            disabled: !mayAuthor(), run: onTarget(() => shapePaint.openPaintTools(kind, shape)) };
    }

    function slideContentMenuItems(onSlide) {
        const items = [objectClipboard.pasteMenuItem(onSlide(objectClipboard.pasteObject)), paintMenuItem('background', onSlide)];
        if (canRenameSection(model.deck.slides[model.index])) items.push({
            label: 'Rename section', shortcut: 'F2', icon: menuIcon('M4 16l-1 5 5-1L21 7l-4-4zM14 6l4 4'),
            run: onSlide(() => thumbnailRail.renameSection(rail.children[model.index])),
        });
        return items;
    }

    function boundsMenuItem(run) {
        return { label: 'Size and position', run, icon: menuIcon('M8 3H3v5m13-5h5v5M3 16v5h5m8 0h5v-5M8 8h8v8H8z') };
    }

    function flipMenuItems(shape, onObject) {
        const slide = model.deck.slides[model.index];
        if (!canFlip(shape)) return [];
        return [
            ['horizontal', 'Flip horizontal', 'M12 2v20M3 5l6 14H3zM21 5l-6 14h6z'],
            ['vertical', 'Flip vertical', 'M2 12h20M5 3l14 6V3zM5 21l14-6v6z'],
        ].map(([type, label, path]) => ({
            id: 'flip-' + type, label, icon: menuIcon(path), aliases: 'mirror reflect object shape picture ' + type + 'ly',
            run: onObject(() => {
                if (slide !== model.deck.slides[model.index] || !objects.has(shape) || interaction.gesture || !canOpenSlidePanel()) return;
                const reason = objectCommandBlocked();
                if (reason) return objectMessage(reason, true);
                void runEdit({ kind: 'flip', type, slideId: slide.slideId, shape: shape.id });
            }),
        }));
    }

    function objectMenuItems(shape, onObject) {
        const items = objectClipboard.objectCopyMenuItems(shape, onObject);
        const add = group => {
            if (items.length) items.push(null);
            items.push(...group);
        };
        const picture = pictures.pictureMenuItems(shape, onObject);
        if (picture.length) add(picture);
        if (canAddShapeText(shape)) add([{ label: 'Add text', icon: addTextButton.querySelector('svg'),
            run: onObject(() => textEditor.beginShapeText(shape)) }]);
        if (shape.canEditTextBox === true) add([{ label: 'Text layout', icon: textToolsButton.querySelector('svg'),
            run: onObject(() => window.CellBridgeRibbon.commands.get(textToolsButton.id).execute()) }]);
        if (canStyleShape(shape) || canStyleLine(shape) || canEditGradient(shape)) {
            const styles = ['shapeFill', 'shapeOutline'].filter(kind => canPaint(kind, shape))
                .map(kind => paintMenuItem(kind, onObject, shape));
            if (canStyleOutline(shape)) styles.push({ label: outlineStyleLabel(shape) + '…',
                icon: lineStyleButton.querySelector('svg'), run: onObject(() => dialogs.openLineStyleEditor(shape)) });
            add(styles);
        }
        if (shape.chart) items.push({ label: 'Chart data', run: onObject(() => objects.get(shape).querySelector('.slide-chart-data').click()) });
        const bounds = canEditObjectBounds(shape);
        const transforms = flipMenuItems(shape, onObject);
        if (bounds) transforms.unshift(boundsMenuItem(onObject(() => dialogs.openObjectBoundsEditor(shape))));
        if (transforms.length) add(transforms);
        if (canDeleteObject() || bounds && !shape.chart) add(arrangeMenuItems(onObject(objectAction)));
        return items;
    }

    function arrangeMenuItems(run) {
        const deletion = ['deleteObject', selection.shape.chart ? 'Delete chart' : selection.shape.table ? 'Delete table' : 'Delete object',
            'M4 6h16M9 6V3h6v3m3 0-1 15H7L6 6m4 4v7m4-7v7'];
        const available = canArrange();
        const actions = selection.shape.chart ? [] : [
            ['bringForward', 'Bring forward', 'M3 20h9v-8H3zm15-2V5m-4 4 4-4 4 4'],
            ['sendBackward', 'Send backward', 'M3 4h9v8H3zm15 2v13m-4-4 4 4 4-4'],
            ['bringToFront', 'Bring to front', 'M3 20h9v-8H3zm15-4V6m-4 4 4-4 4 4M14 2h8'],
            ['sendToBack', 'Send to back', 'M3 4h9v8H3zm15 4v10m-4-4 4 4 4-4m-8 8h8'],
        ];
        return [...actions, deletion].map(([kind, label, icon]) => {
            const destructive = kind === 'deleteObject';
            const disabled = destructive ? !canDeleteObject() : !available;
            return { id: kind, label, icon: menuIcon(icon), disabled, destructive,
                title: !disabled ? label : destructive ? 'Grouped objects cannot be deleted here.' : 'Layer order is fixed inside a group.',
                run: () => run(kind) };
        });
    }

    function alignMenuItems(prefix = 'Align') {
        const selectedShapes = selection.objects;
        const alignment = [
            ['left', 'M3 3v18m4-15h13v4H7zm0 8h8v4H7z'],
            ['center', 'M12 3v3m0 4v4m0 4v3M5 6h14v4H5zm3 8h8v4H8z'],
            ['right', 'M21 3v18M4 6h13v4H4zm5 8h8v4H9z'],
            ['top', 'M3 3h18M6 7h4v13H6zm8 0h4v8h-4z'],
            ['middle', 'M3 12h3m4 0h4m4 0h3M6 5h4v14H6zm8 3h4v8h-4z'],
            ['bottom', 'M3 21h18M6 4h4v13H6zm8 5h4v8h-4z'],
        ].map(([direction, icon]) => ({
            id: 'align-' + direction, label: `${prefix} ${direction}`, icon: menuIcon(icon),
            run: () => { if (selection.objects === selectedShapes) gestures.alignSelectedObjects(direction); },
        }));
        const distribution = [
            ['horizontally', 'M3 4v16M21 4v16M10 7h4v10h-4zM5 12h3m8 0h3'],
            ['vertically', 'M4 3h16M4 21h16M7 10h10v4H7zM12 5v3m0 8v3'],
        ].map(([direction, icon], axis) => ({
            id: 'distribute-' + direction, label: 'Distribute ' + direction, icon: menuIcon(icon),
            aliases: 'space objects evenly equal gaps', disabled: selectedShapes.length < 3,
            title: selectedShapes.length < 3 ? 'Select at least three objects.' : 'Keep both end objects in place.',
            run: () => { if (selection.objects === selectedShapes) gestures.distributeObjects(axis); },
        }));
        return [...alignment, ...distribution];
    }

    function showObjectMenu(event) {
        const menu = window.CellBridgeMenu;
        const { target } = event;
        const handle = target.closest('.object-handle');
        if (!menu || !mayAuthor() || event.defaultPrevented ||
            (!handle && target.closest('textarea, input, select, button, [contenteditable]'))) return;
        const textSelectionRange = window.getSelection();
        if (event.type === 'contextmenu' && textSelectionRange && !textSelectionRange.isCollapsed &&
            textSelectionRange.getRangeAt(0).intersectsNode(target)) return;
        if (target === canvas) {
            const slide = model.deck.slides[model.index];
            const onSlide = run => () => { if (model.deck.slides[model.index] === slide && mayAuthor()) run(); };
            canvas.focus({ preventScroll: true });
            menu.open({ anchor: canvas, event, id: 'slide-canvas-menu',
                label: 'Slide actions', items: slideContentMenuItems(onSlide) });
            return;
        }
        const box = handle ? objects.get(selection.shape) : target.closest('.shape.selectable');
        if (!box) return;
        const shape = [...objects.keys()].find(shape => objects.get(shape) === box);
        const cell = target.closest('td[data-row][data-column]');
        if (!shape || cell && !shape.table?.canEdit) return;
        const anchor = cell ?? handle ?? box;
        selectObject(shape);
        const row = Number(cell?.dataset.row), column = Number(cell?.dataset.column);
        const range = rangeForCells();
        if (cell && !(range && cellInRange(row, column, cell.rowSpan, cell.colSpan, range))) tables.selectCell(row, column);
        const activeCell = selection.cell;

        const onObject = run => (...args) => {
            if (anchor.isConnected && objects.get(shape) === box && selection.shape === shape && mayAuthor() &&
                (!cell || selection.cell === activeCell)) run(...args);
        };
        const items = [];
        if (cell) {
            items.push({ label: 'Edit cell', run: onObject(() => {
                tables.selectCell(row, column);
                cellEditor.openCellEditor();
            }) }, objectClipboard.cellCopyMenuItem(shape, onObject));
            if (canChangeTableLayout(shape)) items.push(null, ...tables.tableMenuItems(onObject(tables.tableAction)));
            if (shape.table.canSeparateObjects) items.push(null, { label: 'Separate objects', run: onObject(tables.separateTableObjects) });
            const copyItems = objectClipboard.objectCopyMenuItems(shape, onObject);
            if (copyItems.length) items.push(null, ...copyItems);
        } else {
            const field = box.querySelector('textarea:not([readonly])');
            if (field && !canAddShapeText(shape)) items.push({ label: 'Edit text', run: onObject(() => field.focus({ preventScroll: true })) });
            const actions = objectMenuItems(shape, onObject);
            if (items.length && actions.length) items.push(null);
            items.push(...actions);
        }
        if (!items.length) return;
        anchor.focus({ preventScroll: true });
        menu.open({
            anchor, event, id: cell ? 'slide-cell-menu' : 'slide-object-menu',
            label: cell ? 'Table cell actions' : 'Object actions', items,
        });
    }

    duplicateObjectButton.addEventListener('click', () => objectClipboard.duplicateObject(selection.shape));
    byId('object-bounds').addEventListener('click', () => {
        if (mayAuthor() && canEditObjectBounds(selection.shape)) dialogs.openObjectBoundsEditor(selection.shape);
    });
    byId('rotate-object').addEventListener('click', () => {
        if (mayAuthor() && selection.shape && !byId('rotate-object').disabled) gestures.turnObject(selection.shape, 90);
    });
    byId('delete-chart').addEventListener('click', () => {
        if (mayAuthor() && selection.shape?.chart) objectAction('deleteObject');
    });

    canvas.addEventListener('contextmenu', showObjectMenu);
    canvas.addEventListener('keydown', event => {
        if (isContextMenuKey(event)) showObjectMenu(event);
    });

    bindToolbarMenu(objectActions, 'slide-arrange-menu', () => {
        const shape = selection.shape;
        const onObject = run => (...args) => { if (selection.shape === shape && mayAuthor()) run(...args); };
        return objectMenuItems(shape, onObject);
    });
    bindToolbarMenu(alignObjects, 'slide-align-menu', alignMenuItems);

    return { objectAction, slideContentMenuItems, flipMenuItems, arrangeMenuItems, alignMenuItems };
}
