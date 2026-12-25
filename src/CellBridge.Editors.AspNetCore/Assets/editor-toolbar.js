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

    const focusable = 'button, select, input:not([type="hidden"]), textarea, a[href], summary, [tabindex]';
    const directionKeys = ['ArrowLeft', 'ArrowRight', 'ArrowDown', 'ArrowUp', 'Home', 'End', 'PageUp', 'PageDown'];
    let previousEditor;
    let pointerInStrip = false;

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

    // Narrow-viewport overflow button ("..."). Hidden on desktop when all tools fit.
    const overflowButton = document.createElement('button');
    overflowButton.type = 'button';
    overflowButton.className = 'editor-overflow-trigger';
    overflowButton.setAttribute('aria-label', 'More tools');
    overflowButton.title = 'More tools';
    overflowButton.setAttribute('aria-haspopup', 'menu');
    overflowButton.setAttribute('aria-expanded', 'false');
    overflowButton.hidden = true;
    overflowButton.innerHTML = '<svg aria-hidden="true" viewBox="0 0 24 24"><circle cx="5" cy="12" r="1.5" fill="currentColor" stroke="none"/><circle cx="12" cy="12" r="1.5" fill="currentColor" stroke="none"/><circle cx="19" cy="12" r="1.5" fill="currentColor" stroke="none"/></svg>';
    strip.after(overflowButton);

    function controlLabel(node) {
        return (node.getAttribute('aria-label') || node.title || node.textContent || '').trim();
    }

    function clippedControls() {
        const clip = strip.getBoundingClientRect();
        const items = [];
        for (const control of strip.querySelectorAll('button[type="button"], select, input[type="color"], input[type="number"]')) {
            if (!control.isConnected || control.closest('[hidden], [inert]') || control.closest('#word-style-gallery')) continue;
            if (!control.getClientRects().length) continue;
            const clippedFlag = Boolean(control.closest('[data-toolbar-clipped]'));
            if (!clippedFlag && getComputedStyle(control).visibility !== 'visible') continue;
            const item = control.closest('.editor-split, .color-tool, .color-picker, .point-size') ?? control;
            const rect = item.getBoundingClientRect();
            if (rect.width === 0 || rect.height === 0) continue;
            if (!clippedFlag && rect.right <= clip.right + 1 && rect.left >= clip.left - 1) continue;
            const label = controlLabel(control);
            if (!label) continue;
            const svg = control.querySelector('svg') ?? control.closest('label')?.querySelector('svg');
            items.push({
                label,
                icon: svg ?? undefined,
                checked: control.hasAttribute('aria-pressed') ? control.getAttribute('aria-pressed') === 'true' : undefined,
                disabled: control.matches(':disabled, [aria-disabled="true"]'),
                run() {
                    if (control.matches(':disabled, [aria-disabled="true"]')) return;
                    if (control.matches('select, input[type="number"], input[type="text"]')) {
                        revealFocus(control);
                        focus(control);
                    } else if (control.matches('input[type="color"]')) {
                        revealFocus(control.closest('.color-picker') ?? control);
                        control.click();
                    } else {
                        control.click();
                    }
                },
            });
        }
        return items;
    }

    overflowButton.addEventListener('mousedown', event => {
        if (event.button === 0) event.preventDefault();
    });
    overflowButton.addEventListener('click', () => {
        const menu = window.CellBridgeMenu;
        if (!menu || overflowButton.hidden) return;
        if (overflowButton.getAttribute('aria-expanded') === 'true') {
            menu.close(true);
            return;
        }
        const items = clippedControls();
        if (!items.length) return;
        overflowButton.setAttribute('aria-expanded', 'true');
        menu.open({
            id: 'editor-toolbar-overflow-menu',
            anchor: overflowButton,
            label: 'More tools',
            items,
            restoreFocusOnRun: false,
            onClose: () => overflowButton.setAttribute('aria-expanded', 'false'),
        });
    });

    function markClipped() {
        for (const node of strip.querySelectorAll('[data-toolbar-clipped]')) {
            delete node.dataset.toolbarClipped;
        }
        if (overflowButton.hidden) return;
        const clip = strip.getBoundingClientRect();
        if (clip.width <= 0) return;
        const focused = document.activeElement;
        for (const group of strip.querySelectorAll(':scope > .editor-group')) {
            for (const item of group.children) {
                if (item.hidden || (focused && item.contains(focused))) continue;
                const rect = item.getBoundingClientRect();
                if (rect.width === 0 || rect.height === 0) continue;
                // Hide only items partially straddling the strip edge so no half-cut icon peeks beside "...".
                const straddlesRight = rect.left < clip.right && rect.right > clip.right - 1;
                const straddlesLeft = rect.right > clip.left && rect.left < clip.left + 1;
                if (straddlesRight || straddlesLeft) {
                    item.dataset.toolbarClipped = '';
                }
            }
        }
    }

    function fitStrip() {
        const width = toolbar.clientWidth;
        const overflow = width > 0 && strip.scrollWidth > width + 1;
        const focused = document.activeElement;
        overflowButton.hidden = !overflow;
        if (!overflow && focused === overflowButton) focus(firstControl(strip));
        markClipped();
    }

    function revealFocus(target) {
        if (pointerInStrip || !strip.contains(target) || strip.scrollWidth <= strip.clientWidth) return;
        const bounds = target.getBoundingClientRect();
        const visibleLeft = strip.getBoundingClientRect().left + strip.clientLeft;
        const before = bounds.left - visibleLeft;
        const after = bounds.right - visibleLeft - strip.clientWidth;
        if (before < 0) strip.scrollLeft += Math.floor(before);
        else if (after > 0) strip.scrollLeft += Math.ceil(Math.min(before, after));
        markClipped();
    }

    // Rule 2: Clicking toolbar buttons never steals focus from the document/grid/slide.
    strip.addEventListener('mousedown', event => {
        if (event.button !== 0) return;
        if (event.target.closest('input:is([type="text"], [type="number"]), select')) return;
        if (event.target.closest('button, .color-picker')) event.preventDefault();
    });

    function handleToolKeys(event) {
        if (event.isComposing || document.body.classList.contains('presenting')) return;
        if (directionKeys.includes(event.key)) event.stopPropagation();
        if (event.defaultPrevented) return;
        if (event.key === 'Escape' && visible(previousEditor)) {
            focusEditor(previousEditor);
            event.preventDefault();
            event.stopPropagation();
        }
    }

    toolbar.addEventListener('keydown', handleToolKeys);
    document.addEventListener('pointerdown', event => {
        pointerInStrip = strip.contains(event.target);
    }, true);
    for (const type of ['click', 'pointercancel']) {
        document.addEventListener(type, () => { pointerInStrip = false; }, true);
    }
    document.addEventListener('keydown', event => {
        pointerInStrip = false;
        // A touch or wheel scroll can leave the focused control outside the visible strip.
        if (!event.isComposing && event.key !== 'Escape' && event.key !== 'Tab') revealFocus(event.target);
    }, true);
    document.addEventListener('focusin', event => {
        const { target, relatedTarget } = event;
        if (toolbar.contains(target) && editorContains(relatedTarget)) previousEditor = relatedTarget;
        revealFocus(target);
    });

    // Let editor key handlers update selection before moving focus to the toolbar.
    document.addEventListener('keydown', event => {
        const { target } = event;
        if (event.defaultPrevented || event.isComposing || !event.altKey || event.ctrlKey || event.metaKey ||
            event.shiftKey || event.key !== 'F10' || !editorContains(target) || !visible(target) ||
            document.querySelector('dialog[open]:not([data-editor-sidepanel])') || document.body.classList.contains('presenting')) return;
        const control = firstControl(strip);
        if (!control) return;
        event.preventDefault();
        previousEditor = target;
        focus(control);
    });

    strip.addEventListener('scroll', markClipped, { passive: true });
    window.addEventListener('resize', fitStrip);
    if (typeof ResizeObserver === 'function') {
        const size = new ResizeObserver(fitStrip);
        size.observe(strip);
        for (const group of strip.children) size.observe(group);
    }
    fitStrip();
})();
