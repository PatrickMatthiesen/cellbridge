(() => {
    'use strict';

    const mac = /Mac|iPhone|iPad/.test(navigator.platform);
    let container;
    let definitions = [];
    let buttons = [];
    let openIndex = -1;
    let opening = false;
    let sessionOrigin;

    function findBar() {
        return document.querySelector('.editor-menubar[role="menubar"]');
    }

    function normalizeShortcut(shortcut) {
        if (!shortcut) return '';
        return shortcut.split(/\s+/)[0]
            .replace(/^Control\+/, mac ? '⌘' : 'Ctrl+')
            .replace(/^Meta\+/, mac ? '⌘' : 'Ctrl+');
    }

    function pickShortcut(shortcut) {
        if (!shortcut) return undefined;
        const parts = shortcut.split(/\s+/).filter(Boolean);
        const preferred = mac ? 'Meta+' : 'Control+';
        return parts.find(value => value.startsWith(preferred)) ?? parts[0];
    }

    function flattenCommands(items, path, out) {
        for (const item of items) {
            if (!item || item.type === 'heading') continue;
            if (Array.isArray(item.submenu) || typeof item.submenu === 'function') {
                const children = typeof item.submenu === 'function' ? item.submenu() : item.submenu;
                flattenCommands(children ?? [], [...path, item.label], out);
                continue;
            }
            if (!item.label || typeof item.run !== 'function') continue;
            out.push({
                id: item.id,
                label: item.label,
                description: item.description ?? path.join(' · '),
                aliases: item.aliases,
                shortcut: pickShortcut(item.shortcut),
                icon: item.iconName ?? 'action',
                disabled: Boolean(item.disabled),
                reason: item.reason,
                submenu: Boolean(item.opensDialog || item.opensPanel),
                run: item.run,
            });
        }
    }

    function setRoving(index) {
        for (let i = 0; i < buttons.length; i++) {
            buttons[i].tabIndex = i === index ? 0 : -1;
        }
    }

    function close(restoreFocus = false) {
        if (openIndex < 0) return;
        const previous = openIndex;
        openIndex = -1;
        sessionOrigin = undefined;
        buttons[previous]?.setAttribute('aria-expanded', 'false');
        window.CellBridgeMenu?.close(restoreFocus);
    }

    function openMenu(index, { focusItem = true } = {}) {
        const menuApi = window.CellBridgeMenu;
        if (!menuApi || index < 0 || index >= definitions.length) return;
        const def = definitions[index];
        const button = buttons[index];
        if (!button || button.disabled) return;
        const items = typeof def.items === 'function' ? def.items() : def.items;
        if (!items?.length) return;

        if (openIndex < 0) {
            sessionOrigin = document.activeElement instanceof HTMLElement && document.activeElement !== document.body
                ? document.activeElement : button;
        }
        opening = true;
        if (openIndex >= 0 && openIndex !== index) {
            buttons[openIndex]?.setAttribute('aria-expanded', 'false');
        }
        openIndex = index;
        setRoving(index);
        button.setAttribute('aria-expanded', 'true');
        menuApi.open({
            id: 'editor-menubar-menu-' + def.id,
            anchor: button,
            label: def.label + ' menu',
            items,
            focusFirst: focusItem,
            restoreFocusOnRun: false,
            focusOrigin: sessionOrigin,
            onArrowHorizontal(step) {
                const next = (index + step + definitions.length) % definitions.length;
                openMenu(next, { focusItem: true });
            },
            onClose() {
                if (opening) return;
                if (openIndex === index) {
                    openIndex = -1;
                    sessionOrigin = undefined;
                }
                button.setAttribute('aria-expanded', 'false');
            },
        });
        opening = false;
    }

    function register(menus) {
        container = findBar();
        if (!container) return;
        close(false);
        definitions = menus;
        buttons = [];
        const fragment = document.createDocumentFragment();
        for (let i = 0; i < menus.length; i++) {
            const def = menus[i];
            const button = document.createElement('button');
            button.type = 'button';
            button.id = 'menubar-' + def.id;
            button.setAttribute('role', 'menuitem');
            button.setAttribute('aria-haspopup', 'menu');
            button.setAttribute('aria-expanded', 'false');
            button.tabIndex = i === 0 ? 0 : -1;
            button.textContent = def.label;
            button.addEventListener('mousedown', event => {
                if (event.button === 0) event.preventDefault();
            });
            button.addEventListener('click', event => {
                event.preventDefault();
                if (openIndex === i && window.CellBridgeMenu?.isOpen) close(false);
                else openMenu(i, { focusItem: event.detail === 0 });
            });
            button.addEventListener('pointerenter', event => {
                if (event.pointerType === 'touch') return;
                if (openIndex >= 0 && openIndex !== i && window.CellBridgeMenu?.isOpen) {
                    const keepFocusInMenu = Boolean(document.activeElement?.closest?.('.editor-menu, .editor-menubar'));
                    openMenu(i, { focusItem: keepFocusInMenu });
                }
            });
            button.addEventListener('keydown', event => {
                if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey) return;
                if (event.key === 'ArrowRight' || event.key === 'ArrowLeft') {
                    event.preventDefault();
                    const step = event.key === 'ArrowRight' ? 1 : -1;
                    const next = (i + step + buttons.length) % buttons.length;
                    setRoving(next);
                    if (openIndex >= 0) openMenu(next, { focusItem: true });
                    else buttons[next].focus({ preventScroll: true });
                } else if (event.key === 'ArrowDown' || event.key === 'Enter' || event.key === ' ') {
                    event.preventDefault();
                    openMenu(i, { focusItem: true });
                } else if (event.key === 'Home') {
                    event.preventDefault();
                    setRoving(0);
                    buttons[0].focus({ preventScroll: true });
                } else if (event.key === 'End') {
                    event.preventDefault();
                    setRoving(buttons.length - 1);
                    buttons.at(-1).focus({ preventScroll: true });
                } else if (event.key === 'Escape') {
                    if (openIndex >= 0) {
                        event.preventDefault();
                        close(true);
                    }
                }
            });
            buttons.push(button);
            fragment.append(button);
        }
        container.replaceChildren(fragment);
    }

    function commands() {
        const result = [];
        for (const def of definitions) {
            const items = typeof def.items === 'function' ? def.items() : def.items;
            if (Array.isArray(items)) flattenCommands(items, [def.label], result);
        }
        return result;
    }

    window.CellBridgeMenubar = {
        register,
        close,
        open: id => {
            const index = definitions.findIndex(def => def.id === id);
            if (index >= 0) openMenu(index, { focusItem: true });
        },
        commands,
        normalizeShortcut,
        get isOpen() { return openIndex >= 0 && Boolean(window.CellBridgeMenu?.isOpen); },
    };
})();
