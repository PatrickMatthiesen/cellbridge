import {
    canvas, changeLayoutButton, duplicateSlideButton, layoutButton, newSlideButton,
    presentButton, rail, slideActions, thumbnails,
} from './dom.js';
import { svgElement } from './drawing.js';
import { canRenameSection, mayAuthor, slideActionAvailable } from './guards.js';
import {
    bindToolbarMenu, bindToolbarMenuTrigger, commandModifier, isContextMenuKey, menuIcon, ribbonAnchor,
} from './menus.js';
import { model, saveState } from './state.js';

export const slideLayouts = [
    ['title', 'Title slide', [
        ['title', 22, 24, 68, 6], ['text', 34, 36, 44, 3],
    ]],
    ['titleContent', 'Title and content', [
        ['title', 10, 9, 47, 5], ['content', 10, 20, 92, 33],
    ]],
    ['section', 'Section header', [
        ['title', 10, 34, 67, 6], ['text', 10, 46, 43, 3],
    ]],
    ['twoContent', 'Two content', [
        ['title', 10, 9, 47, 5], ['content', 10, 20, 43, 33], ['content', 59, 20, 43, 33],
    ]],
    ['comparison', 'Comparison', [
        ['title', 10, 9, 47, 5], ['text', 10, 21, 28, 4], ['text', 59, 21, 28, 4],
        ['content', 10, 29, 43, 24], ['content', 59, 29, 43, 24],
    ]],
    ['titleOnly', 'Title only', [['title', 10, 9, 47, 5]]],
    ['blank', 'Blank', []],
    ['contentCaption', 'Content with caption', [
        ['title', 10, 10, 32, 5], ['title', 10, 18, 24, 5], ['text', 10, 32, 30, 3],
        ['text', 10, 39, 23, 3], ['content', 48, 10, 54, 43],
    ]],
];

export function createSlideCommands({ objectCommands, runEdit, selectSlide, slideShow, thumbnailRail }) {
    async function insertSlide({ type, slide = model.index } = {}) {
        if (newSlideButton.disabled) return;
        if (await runEdit({ kind: 'slideInsert', slide, type })) {
            (canvas.querySelector('textarea') ?? canvas).focus();
        }
    }

    function slideLayoutPreview(type, diagram) {
        const preview = svgElement('svg', {
            class: 'slide-layout-preview', viewBox: '0 0 112 63', 'aria-hidden': 'true', 'data-layout': type,
        });
        for (const [style, x, y, width, height] of diagram) {
            preview.append(svgElement('rect', { class: style, x, y, width, height, rx: 1 }));
        }
        return preview;
    }

    function applySlideLayout(type, change, slide) {
        if (slide !== model.deck.slides[model.index]) return;
        if (!change) void insertSlide({ type });
        else if (!changeLayoutButton.disabled) void runEdit({ kind: 'slideLayout', type });
    }

    function showSlideLayouts(anchor, event, change = false) {
        const menu = window.CellBridgeMenu;
        const trigger = change ? changeLayoutButton : layoutButton;
        if (!menu || trigger.disabled || event?.defaultPrevented) return;
        if (anchor === trigger && trigger.getAttribute('aria-expanded') === 'true') {
            event?.preventDefault();
            menu.close(true);
            return;
        }
        const slide = model.deck.slides[model.index];
        menu.close();
        if (anchor === trigger) trigger.setAttribute('aria-expanded', 'true');
        const placement = ribbonAnchor(anchor);
        menu.open({
            anchor: placement, positionAnchor: placement === layoutButton ? layoutButton.parentElement : placement,
            event, id: 'slide-layout-gallery', label: trigger.getAttribute('aria-label'), columns: 2,
            items: slideLayouts.map(([type, label, diagram]) => ({
                label, preview: slideLayoutPreview(type, diagram),
                title: change ? 'Apply this layout to the current slide.' : 'Insert a new slide with this layout.',
                run: () => {
                    if (anchor.isConnected) applySlideLayout(type, change, slide);
                },
            })),
            onClose: () => { if (anchor === trigger) trigger.setAttribute('aria-expanded', 'false'); },
        });
    }

    const slideCommands = {
        append: 'Add slide at end',
        earlier: 'Move slide earlier',
        later: 'Move slide later',
        slideDuplicate: 'Duplicate slide',
        slideDelete: 'Delete slide',
    };

    const deleteIcon = menuIcon('M4 6h16M9 6V3h6v3m3 0-1 15H7L6 6m4 4v7m4-7v7');

    function slideMenuItem(kind, run = () => slideAction(kind)) {
        return { label: slideCommands[kind], run, disabled: !slideActionAvailable(kind), destructive: kind === 'slideDelete' };
    }

    function slideAction(kind) {
        if (!slideActionAvailable(kind)) return;
        if (kind === 'earlier' || kind === 'later') thumbnailRail.moveSlide(model.index, model.index + (kind === 'earlier' ? -1 : 1));
        else if (kind === 'append') void insertSlide({ slide: model.deck.slides.length - 1 });
        else void runEdit({ kind });
    }

    function showThumbnailMenu(event) {
        const menu = window.CellBridgeMenu;
        const anchor = event.target.closest('.thumbnail');
        if (!menu || !anchor || !model.deck || model.presenting || saveState.authoring) return;
        const number = [...rail.children].indexOf(anchor);
        const slide = model.deck.slides[number];
        if (!slide) return;
        if (number !== model.index) selectSlide(number, false);
        anchor.focus({ preventScroll: true });

        const onSlide = run => () => {
            if (anchor.isConnected && rail.children[model.index] === anchor && model.deck.slides[model.index] === slide) run();
        };
        const commands = [
            ['slideDuplicate', duplicateSlideButton.querySelector('svg')],
            ['earlier', menuIcon('M12 19V5m-6 6 6-6 6 6')],
            ['later', menuIcon('M12 5v14m-6-6 6 6 6-6')],
            ['slideDelete', deleteIcon],
        ];
        const items = [
            { label: 'New slide', icon: newSlideButton.querySelector('svg'), run: onSlide(() => insertSlide()),
                disabled: newSlideButton.disabled, title: newSlideButton.title, shortcut: commandModifier + 'M' },
            { label: 'New slide with layout', icon: menuIcon('M3 5h13v14H3zM3 9h13m-7 0v10M20 3v6m-3-3h6'),
                run: onSlide(() => showSlideLayouts(anchor)), disabled: layoutButton.disabled },
            { label: 'Change slide layout', icon: changeLayoutButton.querySelector('svg'),
                run: onSlide(() => showSlideLayouts(anchor, undefined, true)), disabled: changeLayoutButton.disabled,
                title: changeLayoutButton.title },
            null,
            ...commands.map(([kind, icon]) => ({
                ...slideMenuItem(kind, onSlide(() => slideAction(kind))), icon,
                ...(kind === 'slideDuplicate' && { shortcut: commandModifier + 'D' }),
            })),
            null,
            ...objectCommands.slideContentMenuItems(onSlide),
            null,
            { label: 'Present from here', icon: presentButton.querySelector('svg'), run: onSlide(slideShow.present),
                disabled: presentButton.disabled },
        ];
        menu.open({ anchor, event, id: 'slide-context-menu', label: `Slide ${number + 1} actions`, items });
    }

    newSlideButton.addEventListener('click', () => insertSlide());
    bindToolbarMenuTrigger(layoutButton, event => showSlideLayouts(layoutButton, event));
    bindToolbarMenuTrigger(changeLayoutButton, event => showSlideLayouts(changeLayoutButton, event, true));
    duplicateSlideButton.addEventListener('click', () => slideAction('slideDuplicate'));

    bindToolbarMenu(slideActions, 'slide-actions-menu', () => {
        const slide = model.deck.slides[model.index];
        const onSlide = run => () => { if (model.deck.slides[model.index] === slide && mayAuthor()) run(); };
        return [
            ...['append', 'earlier', 'later'].map(kind => slideMenuItem(kind)), null,
            ...objectCommands.slideContentMenuItems(onSlide), null,
            { ...slideMenuItem('slideDelete', onSlide(() => slideAction('slideDelete'))), icon: deleteIcon },
        ];
    });
    rail.addEventListener('contextmenu', showThumbnailMenu);
    rail.addEventListener('dblclick', event => {
        if (event.target.closest('.thumbnail-section')) thumbnailRail.renameSection(event.target.closest('.thumbnail'));
    });
    rail.addEventListener('keydown', event => {
        if (isContextMenuKey(event)) showThumbnailMenu(event);
        else if (event.key === 'F2' && !event.repeat && !event.isComposing && !event.defaultPrevented &&
            !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey &&
            canRenameSection(thumbnails.get(event.target)?.slide)) {
            event.preventDefault();
            thumbnailRail.renameSection(event.target);
        }
    });

    return { insertSlide, applySlideLayout, slideMenuItem, slideAction };
}
