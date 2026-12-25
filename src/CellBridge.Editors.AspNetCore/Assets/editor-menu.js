(() => {
    'use strict';

    const mac = /Mac|iPhone|iPad/.test(navigator.platform);
    let active;

    function focusAnchor(anchor) {
        if (!anchor.isConnected) return;
        anchor.focus({ preventScroll: true });
        if (anchor.matches(':focus') || anchor.hasAttribute('tabindex')) return;

        // Keep a context target outside the tab order available for dialog focus restoration.
        anchor.setAttribute('tabindex', '-1');
        anchor.focus({ preventScroll: true });
        if (!anchor.matches(':focus')) anchor.removeAttribute('tabindex');
    }

    function closeSubmenu(restoreParent = false) {
        if (!active?.sub) return;
        const { menu, trigger } = active.sub;
        active.sub = undefined;
        menu.remove();
        trigger?.setAttribute('aria-expanded', 'false');
        if (restoreParent && trigger?.isConnected) trigger.focus({ preventScroll: true });
    }

    function close(restoreFocus = false) {
        if (!active) return;
        closeSubmenu(false);
        const { menu, anchor, listeners, observer, onClose } = active;
        active = undefined;
        listeners.abort();
        observer.disconnect();
        menu.remove();
        if (restoreFocus) focusAnchor(anchor);
        onClose?.();
    }

    function positionMenu(menu, anchor, event, { beside = false } = {}) {
        const margin = 8;
        const viewport = window.visualViewport;
        const width = viewport?.width ?? (document.documentElement.clientWidth || window.innerWidth);
        const height = viewport?.height ?? (document.documentElement.clientHeight || window.innerHeight);
        const left = (viewport?.offsetLeft ?? 0) + margin;
        const top = (viewport?.offsetTop ?? 0) + margin;
        const availableWidth = Math.max(0, width - 2 * margin);
        const availableHeight = Math.max(0, height - 2 * margin);
        menu.style.maxWidth = `${availableWidth}px`;
        menu.style.maxHeight = `${availableHeight}px`;

        const size = menu.getBoundingClientRect();
        const bounds = anchor.getBoundingClientRect();
        const atPointer = !beside && event?.type === 'contextmenu' && (event.clientX || event.clientY);
        let x;
        let y;
        if (beside) {
            x = bounds.right + 2;
            if (x + size.width > left + availableWidth && bounds.left - 2 - size.width >= left) {
                x = bounds.left - 2 - size.width;
            }
            y = bounds.top - 5;
        } else {
            x = atPointer ? event.clientX : bounds.left;
            y = atPointer ? event.clientY : bounds.bottom + 4;
            const bottom = top + availableHeight;
            if (!atPointer && y + size.height > bottom && bounds.top - 4 - size.height >= top) {
                y = bounds.top - 4 - size.height;
            }
        }
        menu.style.left = `${Math.max(left, Math.min(x, left + availableWidth - size.width))}px`;
        menu.style.top = `${Math.max(top, Math.min(y, top + availableHeight - size.height))}px`;
    }

    function decoration(className, content) {
        const span = document.createElement('span');
        span.className = className;
        span.setAttribute('aria-hidden', 'true');
        if (typeof content === 'string') span.textContent = content;
        else {
            span.setAttribute('inert', '');
            span.append(content.cloneNode(true));
        }
        return span;
    }

    function chevron() {
        const span = document.createElement('span');
        span.className = 'editor-menu-submenu-arrow';
        span.setAttribute('aria-hidden', 'true');
        span.innerHTML = '<svg viewBox="0 0 24 24"><path d="m9 6 6 6-6 6"/></svg>';
        return span;
    }

    function formatShortcut(shortcut) {
        const parts = shortcut.split(/\s+/).filter(Boolean);
        const preferred = mac ? 'Meta+' : 'Control+';
        const chosen = parts.find(value => value.startsWith(preferred)) ?? parts[0];
        return chosen.replace(/^Control\+/, 'Ctrl+').replace(/^Meta\+/, '⌘');
    }

    function buildItems(menu, items, { gallery, grid, columns, isSubmenu, onRun, onOpenSubmenu }) {
        const buttons = [];
        const rows = [];
        let row;
        for (const item of items) {
            if (item === null) {
                const separator = document.createElement('div');
                separator.className = 'editor-menu-separator';
                separator.setAttribute('role', 'separator');
                menu.append(separator);
                row = undefined;
                continue;
            }
            if (item.type === 'heading') {
                const heading = document.createElement('div');
                heading.className = 'editor-menu-heading';
                heading.setAttribute('role', 'presentation');
                heading.textContent = item.label;
                menu.append(heading);
                row = undefined;
                continue;
            }

            const hasSubmenu = !isSubmenu && (Array.isArray(item.submenu) || typeof item.submenu === 'function');
            const isCheckable = !hasSubmenu && typeof item.checked === 'boolean';
            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'editor-menu-item';
            button.tabIndex = -1;
            button.setAttribute('role', isCheckable ? 'menuitemcheckbox' : 'menuitem');
            button.setAttribute('aria-label', item.label);
            if (isCheckable) button.setAttribute('aria-checked', String(item.checked));
            if (item.current) button.setAttribute('aria-current', 'true');
            if (item.disabled) button.setAttribute('aria-disabled', 'true');
            if (item.destructive) button.classList.add('editor-menu-destructive');
            if (item.title) button.title = item.title;
            if (hasSubmenu) {
                button.setAttribute('aria-haspopup', 'menu');
                button.setAttribute('aria-expanded', 'false');
            }
            if (gallery && item.preview) button.append(decoration('editor-menu-preview', item.preview));

            const caption = document.createElement('span');
            caption.className = 'editor-menu-caption';
            if (item.icon) caption.append(decoration('editor-menu-icon', item.icon));
            else if (item.checked) caption.append(decoration('editor-menu-icon', '✓'));
            if (!grid) {
                const text = document.createElement('span');
                text.className = 'editor-menu-text';
                text.textContent = item.label;
                caption.append(text);
            }
            if (item.shortcut && !grid) {
                // Keep the command name independent of the platform's shortcut notation.
                button.setAttribute('aria-keyshortcuts', item.shortcut);
                caption.dataset.shortcut = formatShortcut(item.shortcut);
            }
            if (hasSubmenu && !grid) caption.append(chevron());
            button.append(caption);

            button.addEventListener('mousedown', event => {
                if (event.button === 0) event.preventDefault();
            });
            if (hasSubmenu) {
                button.addEventListener('pointerenter', event => {
                    if (event.pointerType === 'touch' || item.disabled) return;
                    const menuRect = menu.getBoundingClientRect();
                    const vw = window.visualViewport?.width ?? window.innerWidth;
                    if (menuRect.right + 220 > vw && menuRect.left < 220) return;
                    onOpenSubmenu(item, button, false);
                });
                button.addEventListener('click', event => {
                    event.stopPropagation();
                    if (item.disabled) return;
                    onOpenSubmenu(item, button, true);
                });
            } else {
                button.addEventListener('pointerenter', event => {
                    if (!isSubmenu && event.pointerType !== 'touch') closeSubmenu(false);
                });
                button.addEventListener('click', event => {
                    event.stopPropagation();
                    if (item.disabled) return;
                    onRun(item);
                });
            }
            if (!row || row.length === (gallery || grid ? columns : 1)) {
                row = [];
                rows.push(row);
            }
            row.push(button);
            buttons.push(button);
            menu.append(button);
        }
        return { buttons, rows };
    }

    function open({
        anchor, positionAnchor = anchor, label, items, event, id, columns = 1, grid = false,
        focusFirst = true, restoreFocusOnRun = true, focusOrigin, onArrowHorizontal, onClose,
    }) {
        event?.preventDefault();
        const origin = focusOrigin ?? (document.activeElement instanceof HTMLElement && document.activeElement !== document.body
            ? document.activeElement : anchor);
        close();
        if (active || !anchor.isConnected || anchor.ownerDocument !== document) return;

        const menu = document.createElement('div');
        menu.className = 'editor-menu';
        menu.tabIndex = -1;
        menu.setAttribute('role', 'menu');
        menu.setAttribute('aria-label', label);
        if (id) menu.id = id;
        const gallery = !grid && Number.isInteger(columns) && columns > 1;
        if (gallery) {
            menu.classList.add('editor-menu-gallery');
            menu.style.setProperty('--editor-menu-columns', columns);
        } else if (grid && Number.isInteger(columns) && columns > 1) {
            menu.classList.add('editor-menu-grid');
            menu.style.setProperty('--editor-menu-columns', columns);
        }

        function runItem(item) {
            if (active?.menu !== menu) return;
            const connected = anchor.isConnected && menu.isConnected;
            close(connected && restoreFocusOnRun);
            if (connected && anchor.isConnected) {
                item.run();
                if (document.activeElement === document.body && !document.querySelector('dialog[open]')) {
                    const fallback = origin?.isConnected && !origin.disabled && origin !== document.body ? origin
                        : anchor.isConnected && !anchor.disabled ? anchor : null;
                    if (fallback) focusAnchor(fallback);
                }
            }
        }

        function openSubmenu(item, trigger, focusSubmenu) {
            if (active?.menu !== menu) return;
            if (active.sub?.trigger === trigger) {
                if (focusSubmenu) active.sub.buttons[0]?.focus({ preventScroll: true });
                return;
            }
            const keepSubmenuFocus = focusSubmenu || Boolean(active.sub?.menu.contains(document.activeElement));
            closeSubmenu(false);
            const subItems = typeof item.submenu === 'function' ? item.submenu() : item.submenu;
            if (!subItems?.length) return;
            const submenu = document.createElement('div');
            submenu.className = 'editor-menu editor-menu-submenu';
            submenu.tabIndex = -1;
            submenu.setAttribute('role', 'menu');
            submenu.setAttribute('aria-label', item.label);
            const built = buildItems(submenu, subItems, {
                gallery: false, grid: false, columns: 1, isSubmenu: true, onRun: runItem, onOpenSubmenu() {},
            });
            trigger.setAttribute('aria-expanded', 'true');
            document.body.append(submenu);
            positionMenu(submenu, trigger, undefined, { beside: true });
            active.sub = { menu: submenu, trigger, buttons: built.buttons, rows: built.rows };
            bindMenuKeys(submenu, built.buttons, built.rows, {
                isSubmenu: true, gallery: false, grid: false, onArrowHorizontal,
            });
            if (keepSubmenuFocus) (built.buttons[0] ?? submenu).focus({ preventScroll: true });
        }

        const { buttons, rows } = buildItems(menu, items, {
            gallery, grid, columns, isSubmenu: false, onRun: runItem, onOpenSubmenu: openSubmenu,
        });

        const listeners = new AbortController();
        const { signal } = listeners;
        const insideAny = target => {
            const path = target?.composedPath ? target.composedPath() : [target];
            return path.includes(menu) || (active?.sub && path.includes(active.sub.menu));
        };
        const dismissOutside = event => {
            if (!insideAny(event)) close();
        };
        const observer = new MutationObserver(() => {
            if (!anchor.isConnected || !menu.isConnected) close();
        });
        active = { menu, anchor, listeners, observer, onClose, sub: undefined };
        document.body.append(menu);
        positionMenu(menu, positionAnchor, event);
        observer.observe(document, { childList: true, subtree: true });

        document.addEventListener('pointerdown', event => {
            if (event.button === 0 && anchor.getAttribute('aria-haspopup') === 'menu' && event.composedPath().includes(anchor)) {
                // Leave focus in the menu until its trigger handles the toggle click.
                event.preventDefault();
                return;
            }
            dismissOutside(event);
        }, { capture: true, signal });
        // A click or scrollbar interaction can blur a button without focusing an outside control.
        document.addEventListener('focusin', dismissOutside, { capture: true, signal });
        document.addEventListener('keydown', event => {
            if (event.isComposing || event.defaultPrevented || active?.menu !== menu) return;
            if (insideAny(event)) return;
            if (event.key === 'Escape') {
                event.preventDefault();
                event.stopPropagation();
                event.stopImmediatePropagation();
                const restore = document.activeElement === document.body;
                close(restore);
                return;
            }
            if (event.key === 'Tab') {
                close(false);
                return;
            }
            if (!event.altKey && !event.ctrlKey && !event.metaKey) {
                if (event.key === 'ArrowDown' || event.key === 'ArrowUp' || event.key === 'Home' || event.key === 'End') {
                    event.preventDefault();
                    event.stopPropagation();
                    event.stopImmediatePropagation();
                    const target = (event.key === 'ArrowUp' || event.key === 'End') ? buttons.at(-1) : buttons[0];
                    (target ?? menu).focus({ preventScroll: true });
                    return;
                }
                if ((event.key === 'ArrowLeft' || event.key === 'ArrowRight') && onArrowHorizontal) {
                    event.preventDefault();
                    event.stopPropagation();
                    event.stopImmediatePropagation();
                    onArrowHorizontal(event.key === 'ArrowRight' ? 1 : -1);
                    return;
                }
            }
            // Block Enter, Space, typing, Delete and editor shortcuts from mutating the document while a menu is open.
            if (['Shift', 'Control', 'Alt', 'Meta', 'CapsLock'].includes(event.key)) return;
            event.preventDefault();
            event.stopPropagation();
            event.stopImmediatePropagation();
        }, { capture: true, signal });
        const strip = anchor.closest('.editor-toolstrip');
        const openedAt = strip?.scrollLeft;
        const { scrollX, scrollY } = window;
        window.addEventListener('scroll', event => {
            // Revealing a tool can queue strip and document scroll events before the click.
            if (event.target === strip && strip.scrollLeft === openedAt) return;
            if (strip && (event.target === document || event.target === window) &&
                window.scrollX === scrollX && window.scrollY === scrollY) return;
            if (event.target === window || event.target.contains?.(anchor)) close();
        }, { capture: true, passive: true, signal });
        window.addEventListener('resize', () => close(), { signal });
        window.visualViewport?.addEventListener('resize', () => close(), { signal });
        window.visualViewport?.addEventListener('scroll', () => close(), { signal });
        window.addEventListener('blur', () => close(), { signal });

        function bindMenuKeys(targetMenu, targetButtons, targetRows, { isSubmenu, gallery: isGallery, grid: isGrid }) {
            targetMenu.addEventListener('keydown', event => {
                event.stopPropagation();
                if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey) return;
                const button = event.target.closest('button');
                let next;
                switch (event.key) {
                    case 'Tab':
                        // Let the browser move to the next or previous stop from the anchor.
                        close(true);
                        return;
                    case 'Escape':
                        event.preventDefault();
                        if (isSubmenu) closeSubmenu(true);
                        else close(true);
                        return;
                    case 'Enter':
                    case ' ':
                        event.preventDefault();
                        if (!event.repeat) button?.click();
                        return;
                    case 'Home':
                        next = targetButtons[0];
                        break;
                    case 'End':
                        next = targetButtons.at(-1);
                        break;
                    case 'ArrowLeft':
                    case 'ArrowRight': {
                        if (isGallery || isGrid) {
                            if (!button) return;
                            const step = event.key === 'ArrowRight' ? 1 : -1;
                            next = targetButtons[(targetButtons.indexOf(button) + step + targetButtons.length) % targetButtons.length];
                            break;
                        }
                        if (isSubmenu && event.key === 'ArrowLeft') {
                            event.preventDefault();
                            closeSubmenu(true);
                            return;
                        }
                        if (!isSubmenu && event.key === 'ArrowRight' && button?.getAttribute('aria-haspopup') === 'menu') {
                            event.preventDefault();
                            button.click();
                            return;
                        }
                        if (onArrowHorizontal) {
                            event.preventDefault();
                            onArrowHorizontal(event.key === 'ArrowRight' ? 1 : -1);
                            return;
                        }
                        return;
                    }
                    case 'ArrowUp':
                    case 'ArrowDown': {
                        if (!button) {
                            next = event.key === 'ArrowDown' ? targetButtons[0] : targetButtons.at(-1);
                            break;
                        }
                        const index = targetRows.findIndex(row => row.includes(button));
                        const column = targetRows[index].indexOf(button);
                        const step = event.key === 'ArrowDown' ? 1 : -1;
                        const nextRow = targetRows[(index + step + targetRows.length) % targetRows.length];
                        next = nextRow[Math.min(column, nextRow.length - 1)];
                        break;
                    }
                    default:
                        return;
                }
                event.preventDefault();
                next?.focus();
            }, { signal });
            targetMenu.addEventListener('keyup', event => event.stopPropagation(), { signal });
        }

        bindMenuKeys(menu, buttons, rows, { isSubmenu: false, gallery, grid });
        if (focusFirst) (buttons[0] ?? menu).focus({ preventScroll: true });
    }

    window.CellBridgeMenu = {
        open,
        close,
        get isOpen() { return Boolean(active?.anchor.isConnected && active.menu.isConnected); },
    };
})();
