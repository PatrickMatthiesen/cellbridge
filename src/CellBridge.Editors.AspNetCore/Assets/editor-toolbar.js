(() => {
    const skip = document.querySelector('.editor-skip');

    function editorAnchor() {
        return skip && document.getElementById(skip.hash.slice(1));
    }

    function focusEditor(target) {
        // Rich text editors must restore their selection through their own focus method.
        if (target.dispatchEvent(new Event('requesteditorfocus', { bubbles: true, cancelable: true }))) target.focus();
    }

    skip?.addEventListener('click', event => {
        event.preventDefault();
        const anchor = editorAnchor();
        const target = skip.dataset.editorFocus ? anchor?.querySelector(skip.dataset.editorFocus) : anchor;
        if (visible(target)) focusEditor(target);
    });

    const toolbar = document.querySelector('.editor-toolbar[data-editor]');
    const strip = toolbar?.querySelector(':scope > .editor-toolstrip');
    if (!strip) return;
    const heading = document.querySelector('.editor-heading');
    const historyGroup = strip.querySelector('.editor-history');

    const focusable = 'button, select, input:not([type="hidden"]), textarea, a[href], summary, [tabindex]';
    const directionKeys = ['ArrowLeft', 'ArrowRight', 'ArrowDown', 'ArrowUp', 'Home', 'End', 'PageUp', 'PageDown'];
    let previousEditor;
    let pointerInStrip = false;
    let tabbing = false;
    let activePanel;

    function visible(node) {
        return Boolean(node?.isConnected && !node.closest('[hidden], [inert]') &&
            node.getClientRects().length && getComputedStyle(node).visibility === 'visible');
    }

    function available(node) {
        return visible(node) && !node.matches(':disabled, [aria-disabled="true"]');
    }

    function firstControl(container) {
        return [...container.querySelectorAll(focusable)].find(node => node.tabIndex >= 0 && available(node));
    }

    function focus(node) {
        node?.focus({ preventScroll: true });
    }

    function editorContains(target) {
        const anchor = editorAnchor();
        return target instanceof Node && (anchor?.contains(target) ||
            toolbar.dataset.editor === 'workbook' && target.closest?.('.formula-bar') && visible(anchor));
    }

    if (!strip.id) strip.id = 'editor-toolstrip';
    const left = scrollButton('left', -1);
    const right = scrollButton('right', 1);
    strip.before(left);
    strip.after(right);

    function scrollButton(direction, step) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'editor-strip-scroll';
        button.dataset.direction = direction;
        button.setAttribute('aria-label', `Scroll tools ${direction}`);
        button.setAttribute('aria-controls', strip.id);
        button.hidden = true;
        button.addEventListener('mousedown', event => {
            if (event.button === 0 && editorContains(document.activeElement)) event.preventDefault();
        });
        button.addEventListener('click', () => {
            if (button.hidden || button.getAttribute('aria-disabled') === 'true') return;
            strip.scrollLeft += step * Math.ceil(strip.clientWidth * 0.8);
            updateScrollButtons();
        });
        return button;
    }

    function updateScrollButtons() {
        left.setAttribute('aria-disabled', String(strip.scrollLeft < 1));
        right.setAttribute('aria-disabled', String(strip.scrollWidth - strip.clientWidth - strip.scrollLeft < 1));
    }

    function fitStrip() {
        // Compare with the whole toolbar's width before reserving space for the buttons.
        const width = toolbar.clientWidth;
        const overflow = width > 0 && strip.scrollWidth > width;
        const focused = document.activeElement;
        left.hidden = right.hidden = !overflow;
        if (overflow) updateScrollButtons();
        else if (focused === left || focused === right) focus(firstControl(strip));
    }

    function revealFocus(target) {
        if (pointerInStrip || !strip.contains(target) || strip.scrollWidth <= strip.clientWidth) return;
        const bounds = target.getBoundingClientRect();
        const visibleLeft = strip.getBoundingClientRect().left + strip.clientLeft;
        const before = bounds.left - visibleLeft;
        const after = bounds.right - visibleLeft - strip.clientWidth;
        if (before < 0) strip.scrollLeft += Math.floor(before);
        else if (after > 0) strip.scrollLeft += Math.ceil(Math.min(before, after));
    }

    function returnToEditor() {
        const target = visible(previousEditor) ? previousEditor : editorAnchor();
        if (visible(target)) focusEditor(target);
    }

    function closePanel(restoreFocus = false) {
        if (!activePanel) return;
        const { trigger, panel, observer, size } = activePanel;
        activePanel = undefined;
        observer.disconnect();
        size?.disconnect();
        panel.hidden = true;
        trigger.setAttribute('aria-expanded', 'false');
        if (restoreFocus && available(trigger)) focus(trigger);
    }

    function positionPanel() {
        if (!activePanel) return;
        const { trigger, panel } = activePanel;
        const anchor = trigger.getBoundingClientRect();
        const clip = strip.getBoundingClientRect();
        if (clip.width && (anchor.right <= clip.left || anchor.left >= clip.right)) {
            const restore = insidePanel(document.activeElement);
            closePanel();
            if (restore) returnToEditor();
            return;
        }

        const viewport = window.visualViewport;
        const margin = 8;
        const width = Math.max(0, (viewport?.width ?? (document.documentElement.clientWidth || window.innerWidth)) - 2 * margin);
        const height = Math.max(0, (viewport?.height ?? (document.documentElement.clientHeight || window.innerHeight)) - 2 * margin);
        const left = (viewport?.offsetLeft ?? 0) + margin;
        const top = (viewport?.offsetTop ?? 0) + margin;
        panel.style.maxWidth = `${width}px`;
        panel.style.maxHeight = `${height}px`;
        const bounds = panel.getBoundingClientRect();
        const below = anchor.bottom + 5;
        const above = anchor.top - bounds.height - 5;
        const y = below + bounds.height > top + height && above >= top ? above : below;
        panel.style.left = `${Math.max(left, Math.min(anchor.left, left + width - bounds.width))}px`;
        panel.style.top = `${Math.max(top, Math.min(y, top + height - bounds.height))}px`;
    }

    function openPanel(trigger) {
        if (!available(trigger) || trigger.getAttribute('aria-expanded') !== 'false') return;
        const panel = document.getElementById(trigger.getAttribute('aria-controls'));
        if (!panel?.matches('.editor-tool-panel[hidden]') || strip.contains(panel)) return;
        closePanel();

        function checkAvailability() {
            if (!strip.contains(trigger) || !available(trigger) || !visible(panel) ||
                trigger.getAttribute('aria-expanded') !== 'true' || trigger.getAttribute('aria-controls') !== panel.id) {
                closePanel();
            }
        }

        const observer = new MutationObserver(checkAvailability);
        const size = typeof ResizeObserver === 'function' ? new ResizeObserver(positionPanel) : undefined;
        activePanel = { trigger, panel, observer, size };
        trigger.setAttribute('aria-expanded', 'true');
        panel.hidden = false;
        checkAvailability();
        if (activePanel?.panel !== panel) return;
        positionPanel();
        if (!activePanel) return;
        observer.observe(document.documentElement, {
            subtree: true,
            childList: true,
            attributes: true,
            attributeFilter: ['aria-controls', 'aria-disabled', 'aria-expanded', 'class', 'disabled', 'hidden', 'inert', 'style'],
        });
        size?.observe(panel);
        const control = firstControl(panel);
        if (!control && !panel.hasAttribute('tabindex')) panel.tabIndex = -1;
        focus(control ?? panel);
    }

    function panelTrigger(target) {
        const trigger = target.closest('button[data-tool-panel][aria-controls]');
        return strip.contains(trigger) ? trigger : undefined;
    }

    function insidePanel(target) {
        if (!activePanel) return false;
        const { trigger, panel } = activePanel;
        return trigger.contains(target) || panel.contains(target);
    }

    toolbar.addEventListener('click', event => {
        const trigger = panelTrigger(event.target);
        if (!trigger) return;
        if (activePanel?.trigger === trigger) closePanel(true);
        else openPanel(trigger);
    });

    function handleToolKeys(event) {
        if (event.isComposing || document.body.classList.contains('presenting')) return;
        if (directionKeys.includes(event.key)) event.stopPropagation();
        if (event.defaultPrevented) return;
        if (event.key === 'ArrowDown' && !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey) {
            const trigger = panelTrigger(event.target);
            if (!trigger || !available(trigger)) return;
            event.preventDefault();
            if (trigger === activePanel?.trigger) focus(firstControl(activePanel.panel) ?? activePanel.panel);
            else openPanel(trigger);
        } else if (event.key === 'Escape') {
            if (insidePanel(event.target)) closePanel(true);
            else if (visible(previousEditor)) focusEditor(previousEditor);
            else return;
            event.preventDefault();
            event.stopPropagation();
        }
    }

    toolbar.addEventListener('keydown', handleToolKeys);
    heading?.addEventListener('keydown', event => {
        if (historyGroup?.contains(event.target)) handleToolKeys(event);
    });
    document.addEventListener('pointerdown', event => {
        pointerInStrip = strip.contains(event.target);
        tabbing = false;
        if (!insidePanel(event.target)) closePanel();
    }, true);
    for (const type of ['click', 'pointercancel']) {
        document.addEventListener(type, () => { pointerInStrip = false; }, true);
    }
    document.addEventListener('keydown', event => {
        pointerInStrip = false;
        // A touch or wheel scroll can leave the focused control outside the visible strip.
        if (!event.isComposing && event.key !== 'Escape' && event.key !== 'Tab') revealFocus(event.target);
        if (event.key !== 'Tab' || !activePanel) return;
        tabbing = true;
        setTimeout(() => { tabbing = false; }, 0);
    }, true);
    document.addEventListener('focusin', event => {
        const { target, relatedTarget } = event;
        if ((toolbar.contains(target) || historyGroup?.contains(target)) && editorContains(relatedTarget)) previousEditor = relatedTarget;
        revealFocus(target);

        if (tabbing && !insidePanel(target)) closePanel();
    });

    // Let editor key handlers update selection before moving focus to the toolbar.
    document.addEventListener('keydown', event => {
        const { target } = event;
        if (event.defaultPrevented || event.isComposing || !event.altKey || event.ctrlKey || event.metaKey ||
            event.shiftKey || event.key !== 'F10' || !editorContains(target) || !visible(target) ||
            document.querySelector('dialog[open]') || document.body.classList.contains('presenting')) return;
        const control = firstControl(strip);
        if (!control) return;
        event.preventDefault();
        previousEditor = target;
        focus(control);
    });

    strip.addEventListener('scroll', () => {
        updateScrollButtons();
        positionPanel();
    }, { passive: true });

    function resize() {
        // Keep a single pair of controls. On narrow screens the title needs the
        // space, so Undo and Redo lead the scrollable tools instead.
        if (heading && historyGroup) {
            const besideTitle = window.innerWidth > 780;
            if (besideTitle !== (historyGroup.parentElement === heading)) {
                const focused = document.activeElement;
                if (besideTitle) heading.append(historyGroup);
                else strip.prepend(historyGroup);
                if (historyGroup.contains(focused)) focus(focused);
            }
        }
        fitStrip();
        positionPanel();
    }

    window.addEventListener('resize', resize);
    window.addEventListener('scroll', positionPanel, { passive: true });
    window.visualViewport?.addEventListener('resize', positionPanel);
    window.visualViewport?.addEventListener('scroll', positionPanel);
    if (typeof ResizeObserver === 'function') {
        const size = new ResizeObserver(resize);
        size.observe(strip);
        for (const group of strip.children) size.observe(group);
    }
    resize();
})();
