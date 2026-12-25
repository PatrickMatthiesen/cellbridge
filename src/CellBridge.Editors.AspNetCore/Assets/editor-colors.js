(() => {
    const columns = 8;
    const theme = [
        ['White', '#ffffff'], ['Ink', '#1d2736'], ['Blue', '#2058ae'], ['Green', '#107349'],
        ['Teal', '#087e8b'], ['Gold', '#cc8500'], ['Rust', '#a63b21'], ['Purple', '#7547a8'],
        ['Mist', '#f5f7fb'], ['Silver', '#cbd5e1'], ['Sky', '#dbeafe'], ['Mint', '#c6efce'],
        ['Aqua', '#c4f1f3'], ['Cream', '#fff2cc'], ['Peach', '#f0af96'], ['Lavender', '#e9dcf9'],
        ['Gray', '#64748b'], ['Slate', '#334155'], ['Navy', '#17365d'], ['Forest', '#14532d'],
        ['Deep teal', '#134e4a'], ['Ochre', '#854d0e'], ['Brick', '#7f1d1d'], ['Plum', '#581c87'],
    ];
    const standard = [
        ['Black', '#000000'], ['Red', '#ff0000'], ['Orange', '#ff9900'], ['Yellow', '#ffff00'],
        ['Lime', '#00ff00'], ['Cyan', '#00ffff'], ['Blue', '#0000ff'], ['Magenta', '#ff00ff'],
    ];
    let recent = [];
    let active;
    const palette = document.createElement('div');
    palette.id = 'editor-color-palette';
    palette.className = 'editor-color-palette';
    palette.setAttribute('role', 'dialog');
    if (palette.showPopover) palette.popover = 'manual';

    function available(input) {
        return input.isConnected && !input.matches(':disabled, [readonly]') &&
            !input.closest('[hidden], [inert], [aria-disabled="true"], dialog:not([open])') &&
            input.getClientRects().length && getComputedStyle(input).visibility === 'visible';
    }

    function close(restore = false) {
        if (!active) return;
        const { input, origin, listeners, observer } = active;
        active = undefined;
        listeners.abort();
        observer.disconnect();
        input.setAttribute('aria-expanded', 'false');
        input.removeAttribute('aria-controls');
        palette.remove();
        if (!restore || !available(input)) return;
        const target = origin && available(origin) ? origin : input;
        // Word restores the DOM selection from editor state on this request.
        if (target.dispatchEvent(new Event('requesteditorfocus', { bubbles: true, cancelable: true }))) {
            target.focus({ preventScroll: true });
        }
    }

    function choose(color) {
        if (!active) return;
        const { input } = active;
        close(true);
        if (!available(input)) return;
        // The displayed value can also represent mixed formatting or no fill.
        input.value = color;
        for (const type of ['input', 'change']) input.dispatchEvent(new Event(type, { bubbles: true }));
    }

    function resetButton(input) {
        const action = input.dataset.colorReset && document.getElementById(input.dataset.colorReset);
        if (!action) return;
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'editor-color-reset';
        button.textContent = action.textContent.trim();
        button.setAttribute('aria-pressed', String(!!input.closest('.color-tool[data-state="none"]')));
        // Keep the current choice focusable even when there's nothing to clear.
        button.setAttribute('aria-disabled', String(action.disabled));
        button.tabIndex = -1;
        button.addEventListener('click', () => {
            if (active?.input !== input || !palette.contains(button) || action.disabled) return;
            close(true);
            if (available(input)) action.click();
        });
        return button;
    }

    // Floating pickers render single-choice swatches only (Rule 3); docked side
    // panel editors opt into custom hex entry via { customHex: true }.
    function render(container, current, onChoose, id = 'editor-color', reset, { customHex = true } = {}) {
        container.replaceChildren();
        const swatches = [];
        if (reset) {
            container.append(reset);
            swatches.push(reset);
        }
        function pick(color) {
            if (onChoose(color) !== false)
                recent = [color, ...recent.filter(value => value !== color)].slice(0, columns);
        }
        function group(label, colors) {
            const heading = document.createElement('div');
            heading.className = 'editor-color-heading';
            heading.textContent = label;
            const grid = document.createElement('div');
            grid.className = 'editor-color-swatches';
            grid.setAttribute('role', 'group');
            grid.setAttribute('aria-label', label);
            container.append(heading, grid);
            for (const [name, color] of colors) {
                const button = document.createElement('button');
                button.type = 'button';
                button.className = 'editor-color-swatch';
                button.dataset.color = color;
                button.title = name + ' ' + color.toUpperCase();
                button.setAttribute('aria-label', button.title);
                button.setAttribute('aria-pressed', String(current === color));
                button.style.backgroundColor = color;
                const [r, g, b] = color.slice(1).match(/../g).map(value => parseInt(value, 16));
                button.style.color = r * 299 + g * 587 + b * 114 > 128000 ? 'black' : 'white';
                button.tabIndex = -1;
                grid.append(button);
                swatches.push(button);
            }
        }
        group('Theme colors', theme);
        group('Standard colors', standard);
        if (recent.length) group('Recent colors', recent.map(color => ['Recent', color]));

        let hex;
        let use;
        let applyHex;
        if (customHex) {
            const custom = document.createElement('div');
            custom.className = 'editor-color-custom';
            const label = document.createElement('label');
            label.htmlFor = id + '-hex';
            label.textContent = 'Hex';
            hex = document.createElement('input');
            hex.id = label.htmlFor;
            hex.type = 'text';
            hex.autocomplete = 'off';
            hex.spellcheck = false;
            hex.placeholder = '#RRGGBB';
            hex.value = current.toUpperCase();
            hex.setAttribute('aria-label', 'Hex color');
            use = document.createElement('button');
            use.type = 'button';
            use.textContent = 'Use color';
            const error = document.createElement('div');
            error.id = id + '-error';
            error.className = 'editor-color-error';
            error.setAttribute('role', 'alert');
            hex.setAttribute('aria-describedby', error.id);
            custom.append(label, hex, use);
            container.append(custom, error);

            applyHex = () => {
                const value = hex.value.trim().replace(/^#/, '').toLowerCase();
                if (/^(?:[\da-f]{3}|[\da-f]{6})$/.test(value)) {
                    pick('#' + (value.length === 3 ? value.replace(/./g, '$&$&') : value));
                    return;
                }
                hex.setAttribute('aria-invalid', 'true');
                error.textContent = 'Enter a color like #369 or #336699.';
                if (container === palette) position();
                hex.focus();
            };
            hex.addEventListener('input', () => {
                error.textContent = '';
                hex.removeAttribute('aria-invalid');
            });
            use.addEventListener('click', applyHex);
        }
        const first = swatches.find(button => button.getAttribute('aria-pressed') === 'true') ?? swatches[0];
        first.tabIndex = 0;
        container.onclick = event => {
            if (event.target.dataset.color) pick(event.target.dataset.color);
        };
        container.onkeydown = event => {
            if (event.isComposing || event.altKey || event.metaKey || event.ctrlKey) return;
            const index = swatches.indexOf(event.target);
            if (hex && event.key === 'Enter' && event.target === hex) {
                event.preventDefault();
                applyHex();
            } else if (index >= 0) {
                const next = {
                    ArrowLeft: index - 1, ArrowRight: index + 1,
                    ArrowUp: reset ? Math.max(0, index - columns) : index - columns,
                    ArrowDown: event.target === reset ? 1 : index + columns,
                    Home: 0, End: swatches.length - 1,
                }[event.key];
                if (next === undefined) return;
                event.preventDefault();
                if (!swatches[next]) return;
                event.target.tabIndex = -1;
                swatches[next].tabIndex = 0;
                swatches[next].focus();
            }
        };
        return { first, hex, use };
    }

    function position(event) {
        if (!active || event?.composedPath().includes(palette)) return;
        const { input } = active;
        if (!available(input)) return close();
        const anchor = (input.closest('.editor-split') ?? input).getBoundingClientRect();
        const viewport = window.visualViewport;
        const left = (viewport?.offsetLeft ?? 0) + 8;
        const top = (viewport?.offsetTop ?? 0) + 8;
        const width = Math.max(0, (viewport?.width ?? (document.documentElement.clientWidth || window.innerWidth)) - 16);
        const height = Math.max(0, (viewport?.height ?? (document.documentElement.clientHeight || window.innerHeight)) - 16);
        palette.style.maxWidth = width + 'px';
        const below = top + height - anchor.bottom - 5;
        const above = anchor.top - top - 5;
        const space = Math.max(above, below);
        palette.style.maxHeight = (space < 150 ? height : Math.min(space, height)) + 'px';
        const bounds = palette.getBoundingClientRect();
        const flip = bounds.height > below && above > below;
        const y = flip ? anchor.top - 5 - bounds.height : anchor.bottom + 5;
        palette.style.left = Math.max(left, Math.min(anchor.left, left + width - bounds.width)) + 'px';
        palette.style.top = Math.max(top, Math.min(y, top + height - bounds.height)) + 'px';
    }

    function open(input) {
        if (active?.input === input) return close(true);
        close();
        if (!available(input)) return;
        const listeners = new AbortController();
        const { signal } = listeners;
        const observer = new MutationObserver(() => {
            if (!available(input)) close();
        });
        const origin = input.closest('.color-picker') && document.activeElement.closest('.ProseMirror, #canvas textarea, #grid');
        const mixed = input.closest('.color-picker[data-mixed], .color-tool[data-state]:not([data-state="color"])');
        const controls = render(palette, mixed ? '' : input.value, choose, 'editor-color', resetButton(input), { customHex: false });
        active = { input, origin, listeners, observer, ...controls };
        palette.setAttribute('aria-label', input.getAttribute('aria-label') || input.labels[0]?.textContent.trim() || 'Choose color');
        input.setAttribute('aria-controls', palette.id);
        input.setAttribute('aria-expanded', 'true');
        // Keep focus and pointer events inside the owning panel, outside its form.
        (input.closest('dialog, .editor-toolbar, #editor-side-panel') ?? document.body).append(palette);
        palette.showPopover?.();
        position();
        palette.scrollTop = 0;
        active.first.focus();
        for (let node = input; node; node = node.parentElement) {
            observer.observe(node, { attributes: true, childList: true,
                attributeFilter: ['hidden', 'open', 'inert', 'disabled', 'readonly', 'aria-disabled', 'class'] });
        }
        for (const type of ['pointerdown', 'click', 'focusin']) {
            document.addEventListener(type, event => {
                if (event.target !== input && !palette.contains(event.target)) close();
            }, { capture: true, signal });
        }
        window.addEventListener('scroll', position, { capture: true, passive: true, signal });
        window.addEventListener('resize', position, { signal });
        window.visualViewport?.addEventListener('resize', position, { signal });
        window.visualViewport?.addEventListener('scroll', position, { signal });
    }

    // Consume Escape before Word's focus mode and the parent panel handle it.
    window.addEventListener('keydown', event => {
        if (!active || event.key !== 'Escape' || event.isComposing || event.keyCode === 229 ||
            !palette.contains(event.target)) return;
        event.preventDefault();
        event.stopImmediatePropagation();
        close(true);
    }, true);
    palette.addEventListener('mousedown', event => {
        if (!event.target.closest('button, input, label')) event.preventDefault();
    });
    palette.addEventListener('keydown', event => {
        event.stopPropagation();
        if (event.key !== 'Tab' || event.isComposing || event.altKey || event.metaKey || event.ctrlKey) return;
        const leaving = event.shiftKey
            ? event.target.matches('.editor-color-swatch, .editor-color-reset')
            : (!active.use || event.target === active.use);
        if (leaving) {
            if (event.shiftKey) event.preventDefault();
            close(true);
        }
    });

    function bindInput(input) {
        if (input.dataset.colorBound) return;
        input.dataset.colorBound = 'true';
        input.setAttribute('aria-haspopup', 'dialog');
        input.setAttribute('aria-expanded', 'false');
        input.addEventListener('mousedown', event => {
            if (event.button === 0) event.preventDefault();
        });
        input.addEventListener('click', event => {
            event.preventDefault();
            open(input);
        });
        input.addEventListener('keydown', event => {
            if (event.isComposing || event.ctrlKey || event.metaKey || !['Enter', ' ', 'ArrowDown'].includes(event.key)) return;
            event.preventDefault();
            event.stopPropagation();
            if (!event.repeat) open(input);
        });
    }

    function openInSidePanel(input, title) {
        if (!input || !window.CellBridgeSidePanel || !available(input)) return false;
        close();
        const mixed = input.closest('.color-picker[data-mixed], .color-tool[data-state]:not([data-state="color"])');
        const host = document.createElement('div');
        host.className = 'editor-color-palette';
        const action = input.dataset.colorReset && document.getElementById(input.dataset.colorReset);
        let reset;
        if (action) {
            reset = document.createElement('button');
            reset.type = 'button';
            reset.className = 'editor-color-reset';
            reset.textContent = action.textContent.trim();
            reset.setAttribute('aria-pressed', String(!!input.closest('.color-tool[data-state="none"]')));
            reset.setAttribute('aria-disabled', String(action.disabled));
            reset.tabIndex = -1;
            reset.addEventListener('click', () => {
                if (action.disabled) return;
                window.CellBridgeSidePanel.close({ restoreFocus: false });
                if (available(input)) action.click();
            });
        }
        const { hex } = render(host, mixed ? '' : input.value, color => {
            if (!available(input)) return false;
            input.value = color;
            for (const type of ['input', 'change']) input.dispatchEvent(new Event(type, { bubbles: true }));
            window.CellBridgeSidePanel.close({ restoreFocus: false });
        }, 'sidepanel-color-' + (input.id || 'picker'), reset, { customHex: true });
        const opened = window.CellBridgeSidePanel.open({
            id: 'custom-color-' + (input.id || 'picker'),
            title: title || input.getAttribute('aria-label') || 'Custom color',
            content: host,
            restoreFocus: () => input,
            focus: false,
        });
        if (opened && hex) {
            hex.focus({ preventScroll: true });
            hex.select();
        }
        return opened;
    }

    window.CellBridgeColors = {
        render,
        openInSidePanel,
        bind: root => root.querySelectorAll('input[type="color"]').forEach(bindInput),
    };

    for (const input of document.querySelectorAll(':is(.color-picker, dialog, .editor-inspector-content) input[type="color"]')) {
        bindInput(input);
    }
})();
