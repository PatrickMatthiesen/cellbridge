(() => {
    'use strict';

    let shell;
    let titleNode;
    let closeButton;
    let bodyNode;
    let active; // { id, kind: 'pane' | 'dialog', dialog, content, placeholder, onClose, canClose, restoreFocus, headerNode }

    function ensureShell() {
        if (shell?.isConnected) return shell;
        shell = document.createElement('aside');
        shell.id = 'editor-side-panel';
        shell.className = 'editor-side-panel';
        shell.hidden = true;
        shell.setAttribute('aria-labelledby', 'editor-side-panel-title');

        const header = document.createElement('div');
        header.className = 'editor-side-panel-header';
        titleNode = document.createElement('h2');
        titleNode.id = 'editor-side-panel-title';
        titleNode.tabIndex = -1;
        closeButton = document.createElement('button');
        closeButton.type = 'button';
        closeButton.id = 'editor-side-panel-close';
        closeButton.className = 'editor-side-panel-close';
        closeButton.setAttribute('aria-label', 'Close side panel');
        closeButton.title = 'Close panel (Esc)';
        closeButton.innerHTML = '<svg aria-hidden="true" viewBox="0 0 24 24"><path d="M6 6l12 12M18 6 6 18"/></svg>';
        closeButton.addEventListener('click', () => close({ restoreFocus: true }));
        header.append(titleNode, closeButton);

        bodyNode = document.createElement('div');
        bodyNode.className = 'editor-side-panel-body';
        shell.append(header, bodyNode);
        shell.addEventListener('keydown', event => {
            if (!active || active.kind !== 'pane' || event.key !== 'Escape' || event.isComposing || event.defaultPrevented) return;
            event.preventDefault();
            event.stopPropagation();
            close({ restoreFocus: true });
        });
        document.body.append(shell);
        return shell;
    }

    function updateTopOffset() {
        const toolbar = document.querySelector('.editor-toolbar[data-editor]');
        const masthead = document.querySelector('.masthead');
        const menubar = document.querySelector('.editor-menubar');
        let bottom = 0;
        for (const node of [masthead, menubar, toolbar]) {
            if (!node || !node.getClientRects().length) continue;
            bottom = Math.max(bottom, Math.round(node.getBoundingClientRect().bottom));
        }
        if (bottom > 0) {
            document.documentElement.style.setProperty('--editor-sidepanel-top', bottom + 'px');
        }
    }

    function observeChrome() {
        updateTopOffset();
        window.addEventListener('resize', updateTopOffset);
        if (typeof ResizeObserver === 'function') {
            const observer = new ResizeObserver(updateTopOffset);
            for (const selector of ['.masthead', '.editor-menubar', '.editor-toolbar[data-editor]', '.editor-chrome']) {
                const node = document.querySelector(selector);
                if (node) observer.observe(node);
            }
        }
    }

    function restoreNode(entry) {
        if (!entry.content) return;
        entry.content.hidden = true;
        entry.content.classList.remove('editor-side-panel-flush');
        if (entry.placeholder?.parentNode) {
            entry.placeholder.replaceWith(entry.content);
        }
    }

    function setBodyFlag(id) {
        if (id) document.body.dataset.sidePanel = id;
        else delete document.body.dataset.sidePanel;
        updateTopOffset();
    }

    function close({ restoreFocus = false, force = false } = {}) {
        if (!active) return true;
        if (!force && active.canClose && active.canClose() === false) return false;
        const previous = active;
        active = undefined;
        setBodyFlag(null);
        if (previous.kind === 'pane') {
            restoreNode(previous);
            if (bodyNode) bodyNode.replaceChildren();
            if (shell) shell.hidden = true;
            previous.onClose?.({ restoreFocus });
            if (restoreFocus && previous.restoreFocus) {
                const target = typeof previous.restoreFocus === 'function' ? previous.restoreFocus() : previous.restoreFocus;
                if (target?.isConnected && !target.disabled) target.focus({ preventScroll: true });
            }
        } else if (previous.kind === 'external') {
            previous.onClose?.({ restoreFocus });
        } else if (previous.kind === 'dialog') {
            const { dialog, headerNode } = previous;
            headerNode?.remove();
            dialog.removeAttribute('data-editor-sidepanel');
            if (dialog.open) {
                const allowed = force || dialog.dispatchEvent(new Event('cancel', { cancelable: true }));
                if (allowed && dialog.open) dialog.close();
            }
            previous.onClose?.({ restoreFocus });
        }
        return true;
    }

    function claimSlot(id, { onClose, canClose } = {}) {
        if (active && active.id !== id) {
            if (!close({ restoreFocus: false })) return false;
        }
        active = { id, kind: 'external', onClose, canClose };
        setBodyFlag(id);
        return true;
    }

    function releaseSlot(id) {
        if (active?.id !== id) return;
        active = undefined;
        setBodyFlag(null);
    }

    function open({ id, title, content, flush = false, onClose, canClose, restoreFocus, focus = true }) {
        if (active && active.id !== id) {
            if (!close({ restoreFocus: false })) return false;
        } else if (active?.id === id) {
            titleNode.textContent = title;
            updateTopOffset();
            if (focus) titleNode.focus({ preventScroll: true });
            return true;
        }
        ensureShell();
        let placeholder;
        if (content.parentNode && content.parentNode !== bodyNode) {
            placeholder = document.createComment('side-panel-slot:' + id);
            content.before(placeholder);
        }
        content.hidden = false;
        content.classList.toggle('editor-side-panel-flush', flush);
        bodyNode.replaceChildren(content);
        titleNode.textContent = title;
        shell.dataset.panelId = id;
        shell.hidden = false;
        active = { id, kind: 'pane', content, placeholder, onClose, canClose, restoreFocus };
        setBodyFlag(id);
        if (focus) {
            const first = content.querySelector('input:not([type="hidden"]):enabled, select:enabled, textarea:enabled, button:enabled');
            (first ?? closeButton).focus({ preventScroll: true });
        }
        return true;
    }

    function dockDialog(dialog, { id, title, canClose, onClose } = {}) {
        if (active && active.dialog !== dialog) {
            if (!close({ restoreFocus: false })) return false;
        }
        if (active?.dialog === dialog) {
            if (title && active.headerTitle) active.headerTitle.textContent = title;
            updateTopOffset();
            return true;
        }
        let headerNode;
        let headerTitle;
        if (!dialog.querySelector(':scope > .editor-side-panel-header')) {
            headerNode = document.createElement('div');
            headerNode.className = 'editor-side-panel-header';
            headerTitle = document.createElement('h2');
            headerTitle.textContent = title || dialog.querySelector('h2')?.textContent || 'Properties';
            const closeBtn = document.createElement('button');
            closeBtn.type = 'button';
            closeBtn.className = 'editor-side-panel-close';
            closeBtn.setAttribute('aria-label', 'Close panel');
            closeBtn.title = 'Close panel (Esc)';
            closeBtn.innerHTML = '<svg aria-hidden="true" viewBox="0 0 24 24"><path d="M6 6l12 12M18 6 6 18"/></svg>';
            closeBtn.addEventListener('click', () => {
                if (dialog.open) {
                    const allowed = dialog.dispatchEvent(new Event('cancel', { cancelable: true }));
                    if (allowed && dialog.open) dialog.close();
                }
            });
            headerNode.append(headerTitle, closeBtn);
            dialog.prepend(headerNode);
        }
        dialog.dataset.editorSidepanel = id || dialog.id || 'inspector';
        dialog.removeAttribute('data-editor-panel');
        dialog.style.left = dialog.style.top = dialog.style.maxWidth = dialog.style.maxHeight = '';
        active = { id: id || dialog.id || 'inspector', kind: 'dialog', dialog, canClose, onClose, headerNode, headerTitle };
        setBodyFlag(active.id);
        dialog.addEventListener('close', () => {
            if (dialog.open) return;
            if (active?.dialog === dialog) {
                active.headerNode?.remove();
                dialog.removeAttribute('data-editor-sidepanel');
                active = undefined;
                setBodyFlag(null);
                onClose?.({ restoreFocus: false });
            }
        }, { once: true });
        return true;
    }

    observeChrome();

    window.CellBridgeSidePanel = {
        open,
        close,
        dockDialog,
        claimSlot,
        releaseSlot,
        updateTopOffset,
        isOpen: id => id ? active?.id === id : Boolean(active),
        get activeId() { return active?.id ?? null; },
        get element() { return shell ?? null; },
    };
})();
