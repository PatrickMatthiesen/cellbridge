(() => {
    'use strict';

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

    function close(restoreFocus = false) {
        if (!active) return;
        const { menu, anchor, listeners, observer, onClose } = active;
        active = undefined;
        listeners.abort();
        observer.disconnect();
        menu.remove();
        if (restoreFocus) focusAnchor(anchor);
        onClose?.();
    }

    function positionMenu(menu, anchor, event) {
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
        const atPointer = event?.type === 'contextmenu' && (event.clientX || event.clientY);
        const x = atPointer ? event.clientX : bounds.left;
        let y = atPointer ? event.clientY : bounds.bottom + 4;
        const bottom = top + availableHeight;
        if (!atPointer && y + size.height > bottom && bounds.top - 4 - size.height >= top) {
            y = bounds.top - 4 - size.height;
        }
        menu.style.left = `${Math.max(left, Math.min(x, left + availableWidth - size.width))}px`;
        menu.style.top = `${Math.max(top, Math.min(y, bottom - size.height))}px`;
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

    function open({ anchor, positionAnchor = anchor, label, items, event, id, columns = 1, onClose }) {
        event?.preventDefault();
        close();
        if (active || !anchor.isConnected || anchor.ownerDocument !== document) return;

        const menu = document.createElement('div');
        menu.className = 'editor-menu';
        menu.tabIndex = -1;
        menu.setAttribute('role', 'menu');
        menu.setAttribute('aria-label', label);
        if (id) menu.id = id;
        const gallery = Number.isInteger(columns) && columns > 1;
        if (gallery) {
            menu.classList.add('editor-menu-gallery');
            menu.style.setProperty('--editor-menu-columns', columns);
        }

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

            const button = document.createElement('button');
            button.type = 'button';
            button.className = 'editor-menu-item';
            button.tabIndex = -1;
            button.setAttribute('role', 'menuitem');
            button.setAttribute('aria-label', item.label);
            if (item.current) button.setAttribute('aria-current', 'true');
            if (item.disabled) button.setAttribute('aria-disabled', 'true');
            if (item.destructive) button.classList.add('editor-menu-destructive');
            if (item.title) button.title = item.title;
            if (gallery && item.preview) button.append(decoration('editor-menu-preview', item.preview));

            const caption = document.createElement('span');
            caption.className = 'editor-menu-caption';
            if (item.icon) caption.append(decoration('editor-menu-icon', item.icon));
            const text = document.createElement('span');
            text.className = 'editor-menu-text';
            text.textContent = item.label;
            caption.append(text);
            if (item.shortcut) {
                // Keep the command name independent of the platform's shortcut notation.
                button.setAttribute('aria-keyshortcuts', item.shortcut);
                caption.dataset.shortcut = item.shortcut.replace(/^Control\+/, 'Ctrl+').replace(/^Meta\+/, '⌘');
            }
            button.append(caption);

            button.addEventListener('click', event => {
                event.stopPropagation();
                if (item.disabled || active?.menu !== menu) return;
                const connected = anchor.isConnected && menu.isConnected;
                close(connected);
                if (connected && anchor.isConnected) item.run();
            });
            if (!row || row.length === (gallery ? columns : 1)) {
                row = [];
                rows.push(row);
            }
            row.push(button);
            buttons.push(button);
            menu.append(button);
        }

        const listeners = new AbortController();
        const { signal } = listeners;
        const dismissOutside = event => {
            if (!event.composedPath().includes(menu)) close();
        };
        const observer = new MutationObserver(() => {
            if (!anchor.isConnected || !menu.isConnected) close();
        });
        active = { menu, anchor, listeners, observer, onClose };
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

        menu.addEventListener('keydown', event => {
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
                    close(true);
                    return;
                case 'Enter':
                case ' ':
                    event.preventDefault();
                    if (!event.repeat) button?.click();
                    return;
                case 'Home':
                    next = buttons[0];
                    break;
                case 'End':
                    next = buttons.at(-1);
                    break;
                case 'ArrowLeft':
                case 'ArrowRight': {
                    if (!gallery || !button) return;
                    const step = event.key === 'ArrowRight' ? 1 : -1;
                    next = buttons[(buttons.indexOf(button) + step + buttons.length) % buttons.length];
                    break;
                }
                case 'ArrowUp':
                case 'ArrowDown': {
                    if (!button) return;
                    const index = rows.findIndex(row => row.includes(button));
                    const column = rows[index].indexOf(button);
                    const step = event.key === 'ArrowDown' ? 1 : -1;
                    const nextRow = rows[(index + step + rows.length) % rows.length];
                    next = nextRow[Math.min(column, nextRow.length - 1)];
                    break;
                }
                default:
                    return;
            }
            event.preventDefault();
            next?.focus();
        }, { signal });
        menu.addEventListener('keyup', event => event.stopPropagation(), { signal });
        (buttons[0] ?? menu).focus({ preventScroll: true });
    }

    window.CellBridgeMenu = {
        open,
        close,
        get isOpen() { return Boolean(active?.anchor.isConnected && active.menu.isConnected); },
    };
})();
