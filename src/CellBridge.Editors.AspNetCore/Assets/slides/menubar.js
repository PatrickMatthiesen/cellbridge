import {
    addTextButton, alignObjects, byId, changeLayoutButton, duplicateObjectButton, duplicateSlideButton,
    findButton, layoutButton, lineStyleButton, linkButton, newSlideButton, notesToggle, presentButton,
    rail, tableToolsButton, textToolsButton,
} from './dom.js';
import { outlineStyleLabel } from './dialogs.js';
import { selectedTextFormat } from './formatting.js';
import { canRenameSection, mayAuthor, slideActionAvailable } from './guards.js';
import { lineTypes } from './insert.js';
import { commandModifier } from './menus.js';
import {
    canAddShapeText, canArrange, canCopyObject, canDeleteObject, canEditObjectBounds, canFlip, canPaint,
    canStyleOutline, canTransform,
} from './shapes.js';
import { slideLayouts } from './slide-commands.js';
import { model, selection } from './state.js';
import { paletteActions } from './themes.js';

export function bindSlidesMenubar({
    dialogs, gestures, insertion, objectClipboard, objectCommands, pictures, runEdit, shapePaint, slideMenu, textEditor, thumbnailRail,
}) {
    if (!window.CellBridgeMenubar) return;

    function clickItem(id, label, options = {}) {
        const node = typeof id === 'string' ? byId(id) : id;
        return {
            id: options.id ?? (typeof id === 'string' ? 'menu-' + id : undefined),
            label,
            shortcut: options.shortcut,
            checked: options.checked,
            destructive: options.destructive,
            opensDialog: options.opensDialog,
            opensPanel: options.opensPanel,
            disabled: options.disabled ?? (!node || node.disabled),
            run: () => {
                if (node && !node.disabled) node.click();
            },
        };
    }

    function zoomSubmenu() {
        const zoom = byId('zoom');
        if (!zoom) return [];
        return [...zoom.options].map(option => ({
            id: 'menu-slide-zoom-' + option.value,
            label: option.textContent,
            checked: zoom.value === option.value,
            disabled: zoom.disabled,
            run: () => {
                if (zoom.disabled) return;
                zoom.value = option.value;
                zoom.dispatchEvent(new Event('change', { bubbles: true }));
            },
        }));
    }

    function themeSubmenu() {
        if (!model.deck) {
            return [{ id: 'menu-theme-none', label: 'No editable theme colors', disabled: true, run: () => {} }];
        }
        const palettes = paletteActions(runEdit);
        if (!palettes.length) {
            return [{ id: 'menu-theme-none', label: 'No editable theme colors', disabled: true, run: () => {} }];
        }
        return palettes.map(palette => ({
            id: 'menu-' + palette.id,
            label: palette.label,
            checked: palette.current,
            disabled: palette.current,
            run: palette.run,
        }));
    }

    function shapeInsertSubmenu() {
        const canInsert = !byId('insert-shape')?.disabled;
        const fill = byId('shape-fill')?.defaultValue?.toUpperCase() || '#F0AF96';
        const shapes = [
            ['rect', 'Rectangle'],
            ['roundRect', 'Rounded rectangle'],
            ['ellipse', 'Ellipse'],
            ['triangle', 'Triangle'],
            ['diamond', 'Diamond'],
            ['arrow', 'Right arrow'],
        ];
        return [
            ...shapes.map(([type, label]) => ({
                id: 'menu-insert-shape-' + type,
                label,
                disabled: !canInsert,
                run: () => { if (canInsert) void runEdit({ kind: 'insertShape', type, color: fill }); },
            })),
            null,
            {
                id: 'menu-customize-shape',
                label: 'Customize shape…',
                opensPanel: true,
                disabled: !canInsert,
                run: () => {
                    if (!canInsert) return;
                    insertion.openCustomizeShape(byId('insert-shape'));
                },
            },
        ];
    }

    function lineInsertSubmenu() {
        const canInsert = !byId('insert-shape')?.disabled;
        return lineTypes.map(([type, label]) => ({
            id: 'menu-insert-' + type,
            label,
            disabled: !canInsert,
            run: () => { if (canInsert) void runEdit({ kind: 'insertShape', type }); },
        }));
    }

    function layoutSubmenu() {
        const slide = model.deck?.slides[model.index];
        const disabled = changeLayoutButton.disabled || !slide;
        return slideLayouts.map(([type, label]) => ({
            id: 'menu-layout-' + type,
            label,
            disabled,
            run: () => { if (!disabled) slideMenu.applySlideLayout(type, true, slide); },
        }));
    }

    window.CellBridgeMenubar.register([
        {
            id: 'file',
            label: 'File',
            items: () => {
                const saveButton = byId('save');
                const versionButton = byId('version-history');
                return [
                    clickItem(saveButton, 'Save', {
                        id: 'menu-slides-save',
                        shortcut: commandModifier + 'S',
                    }),
                    null,
                    clickItem('download-copy', 'Download a copy (.pptx)'),
                    {
                        id: 'menu-version-history',
                        label: 'Version history',
                        opensPanel: true,
                        disabled: !versionButton || versionButton.hidden || versionButton.disabled,
                        run: () => versionButton?.click(),
                    },
                    null,
                    {
                        id: 'menu-theme-colors',
                        label: 'Theme colors',
                        disabled: byId('theme-colors')?.disabled ?? true,
                        submenu: themeSubmenu,
                    },
                ];
            },
        },
        {
            id: 'edit',
            label: 'Edit',
            items: () => {
                const shape = selection.shape;
                const canCopy = mayAuthor() && canCopyObject(shape) && !objectClipboard.copyObjectReason(shape);
                const paste = model.deck?.slides[model.index] && objectClipboard.pasteCommand(model.deck.slides[model.index]);
                const canDelete = mayAuthor() && canDeleteObject();
                return [
                    clickItem('undo', 'Undo', { shortcut: commandModifier + 'Z' }),
                    clickItem('redo', 'Redo', { shortcut: commandModifier + 'Shift+Z' }),
                    null,
                    {
                        id: 'menu-copy-object',
                        label: 'Copy object',
                        shortcut: commandModifier + 'C',
                        disabled: !canCopy,
                        run: () => { if (canCopy) void objectClipboard.copyObjectToClipboard(shape); },
                    },
                    {
                        id: 'menu-paste-object',
                        label: 'Paste object',
                        shortcut: commandModifier + 'V',
                        disabled: !paste || paste.disabled,
                        run: () => paste?.run?.(),
                    },
                    clickItem(duplicateObjectButton, 'Duplicate object', {
                        id: 'menu-duplicate-object',
                        shortcut: commandModifier + 'D',
                    }),
                    {
                        id: 'menu-delete-object',
                        label: shape?.chart ? 'Delete chart' : shape?.table ? 'Delete table' : 'Delete object',
                        shortcut: 'Delete',
                        destructive: true,
                        disabled: !canDelete,
                        run: () => { if (canDelete) objectCommands.objectAction('deleteObject'); },
                    },
                    null,
                    clickItem(findButton, 'Find in slides…', { id: 'menu-find', shortcut: commandModifier + 'F' }),
                ];
            },
        },
        {
            id: 'view',
            label: 'View',
            items: () => [
                clickItem(presentButton, 'Present from this slide', { id: 'menu-present' }),
                clickItem('presenter-view', 'Presenter view'),
                null,
                clickItem(notesToggle, 'Speaker notes', {
                    id: 'menu-notes',
                    checked: notesToggle.getAttribute('aria-expanded') === 'true',
                }),
                null,
                {
                    id: 'menu-zoom',
                    label: 'Zoom',
                    disabled: byId('zoom')?.disabled ?? true,
                    submenu: zoomSubmenu,
                },
            ],
        },
        {
            id: 'insert',
            label: 'Insert',
            items: () => [
                clickItem('insert-text-box', 'Text box'),
                clickItem('insert-image', 'Image…'),
                {
                    id: 'menu-insert-shape',
                    label: 'Shape',
                    disabled: byId('insert-shape')?.disabled ?? true,
                    submenu: shapeInsertSubmenu,
                },
                {
                    id: 'menu-insert-line',
                    label: 'Line / Arrow',
                    disabled: byId('insert-shape')?.disabled ?? true,
                    submenu: lineInsertSubmenu,
                },
                clickItem('insert-table', 'Table'),
                {
                    id: 'menu-custom-table',
                    label: 'Custom table size…',
                    opensPanel: true,
                    disabled: byId('insert-table')?.disabled ?? true,
                    run: () => { if (!byId('insert-table')?.disabled) insertion.openCustomTable(byId('insert-table')); },
                },
                clickItem('insert-chart', 'Chart…', { opensPanel: true }),
                null,
                clickItem(linkButton, 'Link…', {
                    id: 'menu-slide-link',
                    shortcut: window.CellBridgeCommands?.linkShortcut?.shortcut ?? (commandModifier + 'K'),
                    opensDialog: true,
                }),
            ],
        },
        {
            id: 'format',
            label: 'Format',
            items: () => {
                const enabled = mayAuthor();
                const shape = selection.shape;
                const format = selectedTextFormat();
                const alignItems = [
                    ['left', 'Align left'],
                    ['center', 'Center'],
                    ['right', 'Align right'],
                    ['just', 'Justify'],
                    ['justLow', 'Justify low'],
                    ['dist', 'Distribute'],
                    ['thaiDist', 'Thai distribute'],
                ].map(([value, label]) => ({
                    id: 'menu-text-align-' + value,
                    label,
                    checked: format?.align === value,
                    disabled: byId('bold')?.disabled ?? true,
                    run: () => textEditor.applyFormat('align', value),
                }));
                const canFill = enabled && canPaint('shapeFill', shape);
                const canOutline = enabled && canPaint('shapeOutline', shape);
                const canLine = enabled && canStyleOutline(shape);
                return [
                    {
                        id: 'menu-format-text',
                        label: 'Text',
                        submenu: () => [
                            clickItem('bold', 'Bold', { shortcut: commandModifier + 'B', checked: byId('bold')?.getAttribute('aria-pressed') === 'true' }),
                            clickItem('italic', 'Italic', { shortcut: commandModifier + 'I', checked: byId('italic')?.getAttribute('aria-pressed') === 'true' }),
                            clickItem('underline', 'Underline', { shortcut: commandModifier + 'U', checked: byId('underline')?.getAttribute('aria-pressed') === 'true' }),
                            clickItem('strike', 'Strikethrough', { checked: byId('strike')?.getAttribute('aria-pressed') === 'true' }),
                            null,
                            clickItem('font-family-button', 'Font family…', { id: 'menu-slides-font-family' }),
                            {
                                id: 'menu-slides-font-size',
                                label: 'Font size…',
                                disabled: byId('font-size')?.disabled ?? true,
                                run: () => {
                                    const size = byId('font-size');
                                    if (size && !size.disabled) { size.focus(); size.select(); }
                                },
                            },
                            clickItem('text-color', 'Text color…', { id: 'menu-slides-text-color' }),
                            {
                                id: 'menu-slides-custom-text-color',
                                label: 'Custom text color…',
                                opensPanel: true,
                                disabled: byId('text-color')?.disabled ?? true,
                                run: () => {
                                    const color = byId('text-color');
                                    if (color && !color.disabled) window.CellBridgeColors?.openInSidePanel?.(color, 'Custom text color');
                                },
                            },
                            ...(canAddShapeText(shape) ? [null, clickItem(addTextButton, 'Add text to shape', { id: 'menu-add-shape-text' })] : []),
                        ],
                    },
                    {
                        id: 'menu-format-align',
                        label: 'Align',
                        disabled: byId('bold')?.disabled ?? true,
                        submenu: alignItems,
                    },
                    {
                        id: 'menu-format-lists',
                        label: 'Lists',
                        disabled: byId('bullets')?.disabled ?? true,
                        submenu: () => [
                            clickItem('bullets', 'Bulleted list', { checked: byId('bullets')?.getAttribute('aria-pressed') === 'true' }),
                            clickItem('numbering', 'Numbered list', { checked: byId('numbering')?.getAttribute('aria-pressed') === 'true' }),
                        ],
                    },
                    null,
                    {
                        id: 'menu-shape-fill',
                        label: 'Shape fill & gradient…',
                        opensPanel: true,
                        disabled: !canFill,
                        run: () => { if (canFill) shapePaint.openPaintTools('shapeFill', shape, document.querySelector('[data-slide-paint="shapeFill"]')); },
                    },
                    {
                        id: 'menu-shape-outline',
                        label: 'Shape outline…',
                        opensPanel: true,
                        disabled: !canOutline,
                        run: () => { if (canOutline) shapePaint.openPaintTools('shapeOutline', shape, document.querySelector('[data-slide-paint="shapeOutline"]')); },
                    },
                    {
                        id: 'menu-line-style',
                        label: (canLine ? outlineStyleLabel(shape) : 'Line style') + '…',
                        opensPanel: true,
                        disabled: !canLine,
                        run: () => { if (canLine) dialogs.openLineStyleEditor(shape, lineStyleButton); },
                    },
                    null,
                    clickItem(textToolsButton, 'Text box margins & layout…', {
                        id: 'menu-text-layout',
                        opensPanel: true,
                    }),
                    clickItem(tableToolsButton, 'Table properties…', {
                        id: 'menu-table-properties',
                        opensPanel: true,
                    }),
                    ...(() => {
                        const pictureItems = enabled && shape && pictures
                            ? pictures.pictureMenuItems(shape, fn => () => { if (selection.shape === shape && mayAuthor()) fn(); })
                            : [];
                        return pictureItems.length ? [{
                            id: 'menu-format-picture',
                            label: 'Picture',
                            submenu: pictureItems,
                        }] : [];
                    })(),
                ];
            },
        },
        {
            id: 'slide',
            label: 'Slide',
            items: () => {
                const enabled = mayAuthor();
                const slide = model.deck?.slides[model.index];
                const canBg = enabled && Boolean(slide) && canPaint('background', undefined);
                const items = [
                    clickItem(newSlideButton, 'New slide', { id: 'menu-new-slide', shortcut: commandModifier + 'M' }),
                    clickItem(duplicateSlideButton, 'Duplicate slide', { id: 'menu-duplicate-slide' }),
                    {
                        id: 'menu-delete-slide',
                        label: 'Delete slide',
                        destructive: true,
                        disabled: !slideActionAvailable('slideDelete'),
                        run: () => slideMenu.slideAction('slideDelete'),
                    },
                    null,
                    {
                        id: 'menu-change-layout',
                        label: 'Change layout',
                        disabled: changeLayoutButton.disabled,
                        submenu: layoutSubmenu,
                    },
                    {
                        id: 'menu-slide-background',
                        label: 'Background…',
                        opensPanel: true,
                        disabled: !canBg,
                        run: () => { if (canBg) shapePaint.openPaintTools('background', undefined, byId('menubar-slide')); },
                    },
                    null,
                    {
                        id: 'menu-slide-earlier',
                        label: 'Move slide earlier',
                        disabled: !slideActionAvailable('earlier'),
                        run: () => slideMenu.slideAction('earlier'),
                    },
                    {
                        id: 'menu-slide-later',
                        label: 'Move slide later',
                        disabled: !slideActionAvailable('later'),
                        run: () => slideMenu.slideAction('later'),
                    },
                ];
                if (canRenameSection(slide)) {
                    items.push(null, {
                        id: 'menu-rename-section',
                        label: 'Rename section',
                        shortcut: 'F2',
                        run: () => thumbnailRail.renameSection(rail.children[model.index]),
                    });
                }
                return items;
            },
        },
        {
            id: 'arrange',
            label: 'Arrange',
            items: () => {
                const enabled = mayAuthor();
                const shape = selection.shape;
                const canOrder = enabled && canArrange();
                const canBounds = enabled && canEditObjectBounds(shape);
                const canMulti = !alignObjects.disabled;
                const multiItems = canMulti ? objectCommands.alignMenuItems('Align') : [];
                const alignOnly = multiItems.filter(item => item.id?.startsWith('align-'));
                const distributeOnly = multiItems.filter(item => item.id?.startsWith('distribute-'));
                const flips = enabled && shape && canFlip(shape)
                    ? objectCommands.flipMenuItems(shape, fn => () => { if (selection.shape === shape && mayAuthor()) fn(); })
                    : [];
                const items = [
                    {
                        id: 'menu-arrange-order',
                        label: 'Order',
                        disabled: !canOrder,
                        submenu: () => [
                            ['bringForward', 'Bring forward'],
                            ['sendBackward', 'Send backward'],
                            ['bringToFront', 'Bring to front'],
                            ['sendToBack', 'Send to back'],
                        ].map(([kind, label]) => ({
                            id: 'menu-order-' + kind,
                            label,
                            disabled: !canOrder,
                            run: () => { if (canOrder) objectCommands.objectAction(kind); },
                        })),
                    },
                    {
                        id: 'menu-arrange-align',
                        label: 'Align',
                        disabled: !canMulti,
                        submenu: alignOnly.length ? alignOnly : [{ id: 'menu-align-none', label: 'Select 2+ objects', disabled: true, run: () => {} }],
                    },
                    {
                        id: 'menu-arrange-distribute',
                        label: 'Distribute',
                        disabled: !canMulti || selection.objects.length < 3,
                        submenu: distributeOnly.length ? distributeOnly : [{ id: 'menu-distribute-none', label: 'Select 3+ objects', disabled: true, run: () => {} }],
                    },
                    ...(flips.length ? [{
                        id: 'menu-arrange-flip',
                        label: 'Flip',
                        submenu: flips,
                    }] : []),
                    ...(enabled && shape && gestures && canTransform(shape, 'rotate') ? [{
                        id: 'menu-rotate-clockwise',
                        label: 'Rotate 90° clockwise',
                        run: () => { if (selection.shape === shape && mayAuthor()) gestures.turnObject(shape, 90); },
                    }] : []),
                    null,
                    {
                        id: 'menu-size-position',
                        label: 'Size & position…',
                        opensPanel: true,
                        disabled: !canBounds,
                        run: () => { if (canBounds) dialogs.openObjectBoundsEditor(shape); },
                    },
                ];
                if (shape?.chart) {
                    items.push({
                        id: 'menu-chart-data',
                        label: 'Chart data…',
                        opensPanel: true,
                        run: () => document.querySelector('#canvas .shape[data-selected] .slide-chart-data')?.click(),
                    });
                }
                return items;
            },
        },
    ]);
}
