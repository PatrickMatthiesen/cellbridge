(() => {
    'use strict';

    const skip = document.querySelector('.editor-skip');

    function editorAnchor() {
        const anchor = skip && document.getElementById(skip.hash.slice(1));
        return skip?.dataset.editorFocus ? anchor?.querySelector(skip.dataset.editorFocus) : anchor;
    }

    function focusEditor(target) {
        // Rich text editors must restore their selection through their own focus method.
        if (target.dispatchEvent(new Event('requesteditorfocus', { bubbles: true, cancelable: true }))) target.focus();
    }

    skip?.addEventListener('click', event => {
        event.preventDefault();
        const target = editorAnchor();
        if (visible(target)) focusEditor(target);
    });

    const toolbar = document.querySelector('.editor-toolbar[data-editor]');
    const strip = toolbar?.querySelector(':scope > .editor-toolstrip');
    if (!strip) return;
    const masthead = document.querySelector('.masthead');
    const historyGroup = masthead?.querySelector('.editor-history');
    const file = toolbar.querySelector(':scope > .editor-file-menu');
    const app = toolbar.dataset.editor;
    const focusable = 'button, select, input:not([type="hidden"]), textarea, a[href], summary, [tabindex]';
    const directionKeys = ['ArrowLeft', 'ArrowRight', 'ArrowDown', 'ArrowUp', 'Home', 'End', 'PageUp', 'PageDown'];
    const concealed = '[hidden], [inert], [aria-hidden="true"]';
    const mac = /Mac|iPhone|iPad/.test(navigator.platform);
    let previousEditor;
    let pointerTarget;
    let tabbing = false;
    let activePanel;

    function visible(node) {
        return Boolean(node?.isConnected && !node.closest('[hidden], [inert]') &&
            node.getClientRects().length && getComputedStyle(node).visibility === 'visible');
    }

    function disabled(node) {
        return node.matches(':disabled, [aria-busy="true"]') || Boolean(node.closest('[aria-disabled="true"]'));
    }

    function available(node) {
        return visible(node) && !disabled(node);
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
            app === 'workbook' && target.closest?.('.formula-bar') && visible(anchor));
    }

    function returnToEditor(fallback) {
        const target = available(previousEditor) ? previousEditor : editorAnchor();
        if (available(target)) focusEditor(target);
        else focus(fallback);
    }

    function element(tag, className, text) {
        const node = document.createElement(tag);
        if (className) node.className = className;
        if (text) node.textContent = text;
        return node;
    }

    function button(id, label, icon, size) {
        const node = element('button');
        node.type = 'button';
        if (id) node.id = id;
        node.setAttribute('aria-label', label);
        if (icon) node.dataset.icon = icon;
        else node.textContent = label;
        if (size) node.dataset.size = size;
        return node;
    }

    function name(node) {
        const references = (node.getAttribute('aria-labelledby') ?? '').split(/\s+/);
        const labelled = references.map(id => document.getElementById(id)?.textContent?.trim()).filter(Boolean).join(' ');
        return (labelled || node.getAttribute('aria-label') || node.labels?.[0]?.textContent || '').trim();
    }

    function caption(node) {
        const title = node.title.replace(/\s+\((?:Ctrl|Cmd|Alt|Esc|Shift)\b[^()]*\)$/i, '');
        const text = node.querySelector('.editor-label, .review-label')?.textContent ||
            node.textContent.trim().replace(/\s+/g, ' ');
        return name(node) || node.dataset.label || (text && /[\p{L}]/u.test(text) ? text : title);
    }

    // Render a placement once. Both layout templates keep the original controls,
    // including the native fields and the editor's selection and event handlers.
    function decorate(node, command) {
        const label = name(node) || command?.label || caption(node);
        const icon = node.dataset.icon || command?.node.dataset.icon;
        if (icon) {
            const svg = window.CellBridgeIcons?.create(icon);
            const old = node.querySelector(':scope > svg');
            if (svg) {
                if (old) old.replaceWith(svg);
                else node.prepend(svg);
            }
        }
        if (!node.matches('button, a')) return;
        if (!node.hasAttribute('aria-label') && !node.hasAttribute('aria-labelledby') && label) {
            node.setAttribute('aria-label', label);
        }
        if (!node.title) node.title = command?.node.title || label;
        if (node.dataset.size || node.dataset.label || file?.contains(node)) {
            const text = node.dataset.label || label;
            const existing = node.querySelector(':scope > span');
            if (existing) {
                existing.classList.add('editor-label');
                if (node.dataset.label) existing.textContent = text;
            } else {
                for (const child of [...node.childNodes]) if (child.nodeType === Node.TEXT_NODE) child.remove();
                node.append(element('span', 'editor-label', text));
            }
        }
    }

    function group(label) {
        const section = element('div', 'editor-group');
        section.setAttribute('role', 'group');
        section.setAttribute('aria-label', label);
        return section;
    }

    const bar = element('div', 'editor-tab-bar');
    const tabList = element('div', 'editor-tab-list');
    tabList.id = 'editor-tab-list';
    tabList.setAttribute('role', 'tablist');
    tabList.setAttribute('aria-label', 'Ribbon tabs');
    const tabs = new Map();
    for (const panel of strip.querySelectorAll(':scope > .editor-tab-panel[data-tab]')) {
        const { tab, context } = panel.dataset;
        const key = tab.toLowerCase().replace(/\s+/g, '-');
        const control = button('editor-tab-' + key, tab);
        control.setAttribute('role', 'tab');
        control.dataset.tab = tab;
        if (context) {
            control.dataset.context = context;
            control.hidden = true;
        }
        if (!panel.id) panel.id = 'editor-panel-' + key;
        panel.setAttribute('role', 'tabpanel');
        panel.setAttribute('aria-labelledby', control.id);
        control.setAttribute('aria-controls', panel.id);
        control.addEventListener('click', () => select(tab));
        tabList.append(control);
        tabs.set(tab, { control, panel });
    }

    function menuButton(id, label, menu, icon) {
        const trigger = button(id, label, icon);
        trigger.dataset.editorMenu = '';
        trigger.setAttribute('aria-haspopup', 'menu');
        trigger.setAttribute('aria-expanded', 'false');
        trigger.setAttribute('aria-controls', menu.id);
        menu.hidden = true;
        menu.classList.add('editor-ribbon-menu');
        menu.setAttribute('aria-labelledby', trigger.id);
        return trigger;
    }

    let fileButton;
    if (file) {
        file.id ||= 'editor-file-menu';
        fileButton = menuButton('editor-file-button', 'File', file);
        bar.append(fileButton);
        const versions = button('version-history', 'Version history', 'history', 'medium');
        versions.hidden = true; // Enabled once the editor registers its version guards.
        const info = button('document-info', 'Document info', 'info', 'medium');
        const keys = button('keyboard-shortcuts', 'Keyboard shortcuts', 'keyboard', 'medium');
        for (const item of [info, keys]) {
            item.setAttribute('aria-haspopup', 'dialog');
            item.addEventListener('click', () => showHelp(item));
        }
        file.append(versions, info, keys);
        for (const item of file.querySelectorAll('button, a')) decorate(item);
    }
    bar.append(tabList);
    toolbar.prepend(bar);

    const layouts = element('div', 'editor-layout-menu');
    layouts.id = 'editor-layout-menu';
    const layoutButton = menuButton('editor-ribbon-layout', 'Ribbon layout', layouts, 'chevron-down');
    strip.after(layoutButton, layouts);
    const view = tabs.get('View')?.panel;
    const appearance = group('Appearance');
    const layoutGroup = group('Ribbon layout');
    const stack = element('div', 'editor-stack');
    layoutGroup.append(stack);
    view?.append(appearance, layoutGroup);

    const media = window.matchMedia?.('(prefers-color-scheme: dark)');
    const prefix = 'cellbridge.editor.' + (document.body.dataset.editorUser || 'guest') + '.';
    const preferences = { layout: 'classic', theme: 'system', background: 'dark' };
    const themes = [['system', 'System', 'system'], ['light', 'Light', 'light'], ['dark', 'Dark', 'dark']];
    const choices = {
        layout: ['classic', 'single-line'], theme: themes.map(([key]) => key), background: ['dark', 'paper'],
    };

    function readPreferences() {
        for (const [key, values] of Object.entries(choices)) {
            try {
                const value = localStorage.getItem(prefix + key);
                preferences[key] = values.includes(value) ? value : values[0];
            } catch { /* The session remains usable when storage is disabled. */ }
        }
    }

    function choose(key, value) {
        preferences[key] = value;
        try { localStorage.setItem(prefix + key, value); } catch { /* Use the in-memory preference. */ }
        applyAppearance();
        resize();
    }

    for (const [layout, label] of [['classic', 'Classic Ribbon'], ['single-line', 'Single-Line Ribbon']]) {
        const item = button('ribbon-' + layout, label, 'check', 'medium');
        item.dataset.layout = layout;
        item.addEventListener('click', () => {
            if (window.innerWidth >= 1024) choose('layout', layout);
        });
        layouts.append(item);
        const row = element('div', 'editor-row');
        const placement = button(null, label, 'layout-' + layout, 'medium');
        placement.dataset.commandRef = item.id;
        row.append(placement);
        stack.append(row);
    }

    for (const [theme, label, icon] of themes) {
        const item = button('editor-theme-' + theme, label + ' theme', icon, 'large');
        item.dataset.label = label;
        item.dataset.theme = theme;
        item.addEventListener('click', () => choose('theme', theme));
        appearance.append(item);
    }
    const background = button('switch-background', 'Switch Background', 'switch-background', 'large');
    if (app === 'word') {
        background.addEventListener('click', () => {
            if (!background.hidden) choose('background', preferences.background === 'paper' ? 'dark' : 'paper');
        });
        appearance.append(background);
    }

    function applyAppearance() {
        const { theme } = preferences;
        const resolved = theme === 'system' ? (media?.matches ? 'dark' : 'light') : theme;
        document.body.dataset.editorTheme = resolved;
        for (const item of appearance.querySelectorAll('[data-theme]')) {
            item.setAttribute('aria-pressed', String(item.dataset.theme === theme));
        }
        if (app === 'word') {
            document.body.dataset.pageBackground = resolved === 'dark' ? preferences.background : 'paper';
            background.hidden = resolved !== 'dark';
            background.setAttribute('aria-pressed', String(preferences.background === 'paper'));
            background.title = preferences.background === 'paper' ? 'Show a dark page' : 'Show white paper';
        }
    }

    function applyLayout() {
        const narrow = window.innerWidth < 1024;
        const layout = narrow ? 'single-line' : preferences.layout;
        if (layout === toolbar.dataset.ribbonLayout && layoutButton.hidden === narrow) return;
        const restore = narrow && (layoutGroup.contains(document.activeElement) || layouts.contains(document.activeElement) ||
            document.activeElement === layoutButton);
        if (narrow && activePanel?.panel === layouts) closePanel();
        document.body.dataset.ribbonLayout = toolbar.dataset.ribbonLayout = layout;
        layoutGroup.hidden = layoutButton.hidden = narrow;
        for (const item of layouts.children) {
            item.disabled = narrow;
            item.setAttribute('aria-checked', String(item.dataset.layout === layout));
        }
        if (restore) focus(tabList.querySelector('[aria-selected="true"]'));
    }

    readPreferences();
    applyAppearance();
    applyLayout();
    media?.addEventListener?.('change', applyAppearance);
    window.addEventListener('storage', event => {
        if (event.key !== null && !event.key.startsWith(prefix)) return;
        readPreferences();
        applyAppearance();
        resize();
    });

    for (const node of document.querySelectorAll('.masthead [data-icon], .editor-toolbar [data-icon], .editor-toolstrip [data-size]')) {
        if (!file?.contains(node) && !node.dataset.commandRef) decorate(node);
    }
    // On phones, keep the native mode picker under a compact live indicator.
    const mode = masthead?.querySelector('#review-mode');
    if (mode && window.CellBridgeIcons) {
        const indicator = element('span', 'editor-mode-icon');
        indicator.setAttribute('aria-hidden', 'true');
        for (const icon of ['edit', 'suggest', 'view']) indicator.append(window.CellBridgeIcons.create(icon));
        mode.after(indicator);
    }

    const commands = createRegistry();
    window.CellBridgeRibbon = { commands, select, context, anchor };

    let selected;
    function select(tab) {
        const next = tabs.get(tab);
        if (!next || next.control.hidden) return false;
        if (selected === next) return true;
        const restore = selected?.panel.contains(document.activeElement) || tabList.contains(document.activeElement) ||
            activePanel?.panel.contains(document.activeElement);
        closePanel();
        selected = next;
        for (const entry of tabs.values()) {
            const active = selected === entry;
            entry.control.setAttribute('aria-selected', String(active));
            entry.control.tabIndex = active ? 0 : -1;
            entry.panel.hidden = !active;
        }
        commands.sync();
        strip.scrollLeft = 0;
        fitTools();
        fitTabs();
        if (restore) focus(next.control);
        return true;
    }

    function context(key, available) {
        for (const entry of tabs.values()) {
            if (!key || entry.panel.dataset.context !== key || entry.control.hidden === !available) continue;
            if (!available && selected === entry) select('Home');
            entry.control.hidden = !available;
            commands.sync();
            fitTabs();
        }
    }

    function anchor(node) {
        const placements = commands.references.get(controlId(node));
        if (placements?.includes(document.activeElement) && visible(document.activeElement)) return document.activeElement;
        if (visible(node)) return node;
        return placements?.find(visible) || (file?.contains(node) ? fileButton : node);
    }

    function controlId(node) {
        if (node.id) return node.id;
        for (const key of ['mark', 'align', 'slidePaint', 'structureCommand', 'tableCommand']) {
            if (node.dataset[key]) return key + '-' + node.dataset[key];
        }
    }

    function shortcuts(node) {
        return (node.getAttribute('aria-keyshortcuts') ?? '').split(/\s+/)
            .filter(value => value && !value.startsWith(mac ? 'Control+' : 'Meta+'));
    }

    // A collapsed ribbon surface does not hide a command from search or
    // its other placements. A hidden editor control is a separate state.
    function concealedControl(node) {
        const hidden = node.closest(concealed);
        return !node.isConnected || Boolean(hidden && !hidden.matches(
            '.editor-tab-panel[hidden], .editor-tool-panel[hidden], .editor-ribbon-menu[hidden], .formula-bar[hidden]'));
    }

    function discoverable(node) {
        if (concealedControl(node)) return false;
        // The narrow masthead omits New comment. Insert and Review still
        // invoke this command, provided the editor has enabled review tools.
        if (node.id === 'add-comment' && !document.body.hasAttribute('data-preview-revision')) {
            return visible(node.parentElement);
        }
        const surface = node.closest('.editor-tab-panel, .editor-tool-panel, .editor-file-menu, .editor-layout-menu, .formula-bar');
        if (!surface || !surface.hidden && !surface.matches('.formula-bar')) return visible(node);
        if (!visible(surface.parentElement) || surface.matches('[inert], [aria-hidden="true"]')) return false;
        for (let part = node; part !== surface; part = part.parentElement) {
            if (part.matches(concealed) || part.style.display === 'none') return false;
        }
        const style = getComputedStyle(node);
        return style.display !== 'none' && style.visibility === 'visible';
    }

    function optionAvailable(option, select) {
        return option.closest('select') === select && !disabled(option) && !option.matches(concealed) &&
            !option.closest('optgroup')?.matches(concealed + ', :disabled');
    }

    function nativeCommand(node, opener) {
        const id = controlId(node);
        const panel = (opener ?? node).closest('.editor-tab-panel');
        const toolPanel = node.closest('.editor-tool-panel');
        const menu = node.closest('.editor-ribbon-menu');
        // A gallery can have its own accessible name inside a ribbon group.
        const section = node.closest('.editor-group[role="group"]') ?? node.closest('[role="group"]');
        const contextTab = panel?.dataset.context && tabs.get(panel.dataset.tab);
        const command = {
            id, node, opener, toolPanel,
            get label() { return caption(node); },
            get icon() {
                return node.dataset.icon || node.querySelector('svg') || node.closest('label')?.querySelector('svg');
            },
            get shortcut() { return shortcuts(node)[0]; },
            get description() {
                return [toolPanel && name(toolPanel), section && section !== toolbar && section !== toolPanel && name(section)]
                    .filter(Boolean).join(' · ') || (menu && name(menu)) || panel?.dataset.tab || (id === 'zoom' ? 'View' : '');
            },
            get submenu() {
                return node.matches('select, input:not([type="checkbox"]), [aria-haspopup], [data-tool-panel], [popovertarget], #insert-image');
            },
            isActive: () => node.matches(':checked, [aria-pressed="true"], [aria-checked="true"], [aria-expanded="true"]'),
            isDisabled: () => !node.isConnected || disabled(node) || Boolean(opener && disabled(opener) || contextTab?.control.hidden),
            isDiscoverable: () => discoverable(node) && (!opener || discoverable(opener)) &&
                (menu !== layouts || !layoutButton.hidden) &&
                (!node.closest('.formula-bar[hidden]') || commands.references.has(id)),
            canExecute(option) {
                return !command.isDisabled() && command.isDiscoverable() && (!option || optionAvailable(option, node));
            },
            execute(option, placement) {
                if (!command.canExecute(option)) return false;
                const target = opener ?? node;
                const picker = !option && node.matches('select, input:not([type="checkbox"])');
                const anchored = !menu && (picker || node.matches('[aria-haspopup], [aria-expanded], [popovertarget]'));
                // A button reference runs on its own tab. Native pickers need
                // their real control exposed, even from a second placement.
                const inPlace = placement && available(placement) && !picker;
                const needsPanel = opener && !inPlace;
                if (!inPlace && panel?.hidden && !select(panel.dataset.tab)) return false;
                if (node.closest('.formula-bar') && !visible(node)) {
                    const placement = commands.references.get(id)?.find(ref => !ref.hidden);
                    const tab = placement?.closest('.editor-tab-panel');
                    if (tab?.hidden && !select(tab.dataset.tab)) return false;
                }
                // The original opener establishes visibility and focus, and
                // some editors require its panel to be open before execution.
                if (needsPanel || anchored) {
                    const trigger = inPlace ? placement : anchor(target);
                    reveal(strip, trigger);
                    focus(trigger);
                }
                if (needsPanel && toolPanel.hidden) opener.click();
                if (!command.canExecute(option) || needsPanel && toolPanel.hidden) return false;
                if (option) {
                    if (node.selectedIndex !== option.index) {
                        node.selectedIndex = option.index;
                        node.dispatchEvent(new Event('input', { bubbles: true }));
                        node.dispatchEvent(new Event('change', { bubbles: true }));
                    }
                } else if (picker) {
                    focus(node);
                    if (node.matches('input[type="color"]')) node.click();
                    else if (node.showPicker && !node.matches('input[type="number"]')) {
                        try { node.showPicker(); } catch { /* Leave the native control focused. */ }
                    }
                } else {
                    if (anchored && needsPanel) focus(node);
                    node.click();
                }
                return true;
            },
        };
        return command;
    }

    function createRegistry() {
        const controls = 'button[type="button"], select:not([multiple]), input:is([type="color"], [type="number"], [type="checkbox"]), a[download]';
        const registered = new Map();
        const references = new Map();

        function register(node, opener) {
            if (node.hasAttribute('data-command-ref') || node.matches('.editor-command-trigger')) return;
            // Document-defined gallery entries have no persistent ID. Keep
            // their native identity and never save document data in recents.
            const key = controlId(node) ?? node;
            if (registered.get(key)?.node !== node) registered.set(key, nativeCommand(node, opener));
        }

        function collect() {
            for (const [key, command] of registered) if (!command.node.isConnected) registered.delete(key);
            for (const root of [strip, file, layouts, ...document.querySelectorAll('.editor-heading, .review-tools, .sheet-actions, .editor-zoom')]) {
                for (const node of root?.querySelectorAll(controls) ?? []) register(node);
            }
            for (const node of masthead?.querySelectorAll(':scope > :is(' + controls + ')') ?? []) register(node);
            for (const node of document.querySelectorAll('[data-editor-command]')) register(node);
            for (const opener of strip.querySelectorAll('button[data-tool-panel][aria-controls]')) {
                const panel = document.getElementById(opener.getAttribute('aria-controls'));
                if (panel?.parentElement !== toolbar || !panel.matches('.editor-tool-panel')) continue;
                for (const node of panel.querySelectorAll(controls)) register(node, opener);
            }
            return registered.values();
        }

        collect();
        // A selection update can touch several source controls in separate
        // microtasks. Mirror the final state once before the next paint.
        let syncFrame = null;
        const observer = new MutationObserver(() => {
            if (!toolbar.isConnected) return observer.disconnect();
            if (syncFrame !== null) return;
            if (!window.requestAnimationFrame) return sync();
            syncFrame = window.requestAnimationFrame(() => {
                syncFrame = null;
                sync();
            });
        });
        const observed = new Set();
        for (const placement of document.querySelectorAll('button[data-command-ref]')) {
            const id = placement.dataset.commandRef;
            const source = document.getElementById(id);
            if (source && !registered.has(id)) register(source);
            const command = registered.get(id);
            if (!command) {
                placement.hidden = true;
                continue;
            }
            if (!references.has(id)) references.set(id, []);
            references.get(id).push(placement);
            decorate(placement, command);
            placement.addEventListener('click', () => command.execute(undefined, placement));
            for (const root of [command.node, command.opener]) {
                for (let part = root; part && part !== document.body; part = part.parentElement) {
                    if (observed.has(part)) break;
                    observed.add(part);
                    observer.observe(part, { attributes: true, attributeFilter: ['hidden', 'inert', 'disabled', 'aria-disabled',
                        'aria-pressed', 'aria-checked', 'aria-expanded', 'aria-busy', 'aria-keyshortcuts', 'title', 'aria-label',
                        'aria-haspopup', 'aria-controls', 'aria-describedby'] });
                }
            }
        }

        function sync() {
            // An explicit change or tab switch flushes any pending work.
            if (syncFrame !== null) {
                window.cancelAnimationFrame?.(syncFrame);
                syncFrame = null;
            }
            observer.takeRecords();
            if (!toolbar.isConnected) return;
            for (const [id, placements] of references) {
                const command = registered.get(id);
                if (!command) continue;
                const node = command.node;
                const hidden = concealedControl(node) || Boolean(command.opener && concealedControl(command.opener));
                const locked = command.isDisabled();
                for (const placement of placements) {
                    if (placement.hidden !== hidden) placement.hidden = hidden;
                    if (placement.disabled !== locked) placement.disabled = locked;
                    for (const attr of ['aria-haspopup', 'aria-expanded', 'aria-keyshortcuts', 'aria-controls', 'aria-describedby']) {
                        const value = node.getAttribute(attr);
                        if (placement.getAttribute(attr) === value) continue;
                        if (value !== null) placement.setAttribute(attr, value);
                        else placement.removeAttribute(attr);
                    }
                    if (node.matches('[aria-pressed], [aria-checked], [type="checkbox"]')) {
                        const pressed = node.getAttribute('aria-pressed') ?? String(command.isActive());
                        if (placement.getAttribute('aria-pressed') !== pressed) placement.setAttribute('aria-pressed', pressed);
                    }
                    const title = node.title || command.label;
                    if (placement.title !== title) placement.title = title;
                    if (node.hasAttribute('aria-label') && placement.getAttribute('aria-label') !== command.label) {
                        placement.setAttribute('aria-label', command.label);
                    }
                }
            }
        }

        sync();
        toolbar.addEventListener('change', sync);
        function get(id) {
            if (!registered.get(id)?.node.isConnected) collect();
            return registered.get(id);
        }
        return { get, values: collect, references, optionAvailable, sync };
    }

    function showHelp(item) {
        closePanel(true);
        const dialog = element('dialog', 'editor-help-dialog');
        const title = element('h2', '', name(item));
        title.id = 'editor-help-title';
        dialog.setAttribute('aria-labelledby', title.id);
        const dismiss = button(null, 'Close', 'close');
        decorate(dismiss);
        const header = element('header');
        header.append(title, dismiss);
        const details = element('dl');
        function row(label, value, tag = 'span') {
            if (!value) return;
            const data = element('dd');
            data.append(element(tag, '', value));
            details.append(element('dt', '', label), data);
        }
        if (item.id === 'document-info') {
            const filename = masthead.querySelector('h1')?.textContent;
            row('Name', filename);
            row('Type', {
                word: /\.docm$/i.test(filename) ? 'Macro-enabled Word document (.docm)' : 'Word document (.docx)',
                workbook: /\.xlsm$/i.test(filename) ? 'Macro-enabled workbook (.xlsm)' : 'Workbook (.xlsx)',
                slides: /\.pptm$/i.test(filename) ? 'Macro-enabled presentation (.pptm)' : 'Presentation (.pptx)'
            }[app]);
            row('Status', (masthead.querySelector('.preview-version-label') ?? masthead.querySelector('.save-status'))?.textContent);
            row('Version', document.body.dataset.previewRevision);
            row('Document ID', document.body.dataset.documentId);
        } else {
            const format = keys => keys.replace('Control+', 'Ctrl+').replace('Meta+', '⌘+')
                .replace(/\+([a-z])$/, (_, key) => '+' + key.toUpperCase());
            const search = masthead.querySelector('.editor-command-trigger');
            if (search) row('Search tools', shortcuts(search).map(format).join('  /  '), 'kbd');
            row('Focus ribbon', 'Alt+F10', 'kbd');
            row('Switch tabs', '←  →', 'kbd');
            row('Close menu or return to editor', 'Esc', 'kbd');
            for (const command of commands.values()) {
                if (command.shortcut && command.isDiscoverable()) {
                    row(command.label, shortcuts(command.node).map(format).join('  /  '), 'kbd');
                }
            }
        }
        dialog.append(header, details);
        toolbar.append(dialog);
        function close() {
            if (dialog.close) dialog.close();
            else dialog.open = false;
            dialog.remove();
            returnToEditor(fileButton);
        }
        dismiss.addEventListener('click', close);
        dialog.addEventListener('keydown', event => {
            event.stopPropagation();
            if (event.key === 'Escape' && !event.isComposing) {
                event.preventDefault();
                close();
            }
        });
        dialog.addEventListener('cancel', event => {
            event.preventDefault();
            close();
        });
        if (dialog.showModal) dialog.showModal();
        else dialog.open = true;
        focus(dismiss);
    }

    function reveal(scroller, target) {
        if (!scroller.contains(target) || scroller.scrollWidth <= scroller.clientWidth) return;
        const bounds = target.getBoundingClientRect();
        const visibleLeft = scroller.getBoundingClientRect().left + scroller.clientLeft;
        const before = bounds.left - visibleLeft;
        const after = bounds.right - visibleLeft - scroller.clientWidth;
        if (before < 0) scroller.scrollLeft += Math.floor(before);
        else if (after > 0) scroller.scrollLeft += Math.ceil(Math.min(before, after));
    }

    function scrollable(scroller, name) {
        function arrow(direction, step) {
            const control = button(null, 'Scroll ' + name + ' ' + direction, 'chevron-' + direction);
            control.className = name === 'tools' ? 'editor-strip-scroll' : 'editor-tab-scroll';
            control.dataset.direction = direction;
            control.setAttribute('aria-controls', scroller.id);
            control.hidden = true;
            decorate(control);
            control.addEventListener('click', () => {
                if (control.hidden || disabled(control)) return;
                scroller.scrollLeft += step * Math.ceil(scroller.clientWidth * 0.8);
                update();
            });
            return control;
        }
        const left = arrow('left', -1);
        const right = arrow('right', 1);
        scroller.before(left);
        scroller.after(right);

        function update() {
            const atStart = scroller.scrollLeft < 1;
            const atEnd = scroller.scrollWidth - scroller.clientWidth - scroller.scrollLeft < 1;
            left.setAttribute('aria-disabled', String(atStart));
            right.setAttribute('aria-disabled', String(atEnd));
            left.tabIndex = atStart ? -1 : 0;
            right.tabIndex = atEnd ? -1 : 0;
        }

        scroller.addEventListener('scroll', () => {
            update();
            positionPanel();
        }, { passive: true });

        return () => {
            // Reserve the arrows only if content exceeds the space available
            // without them, so a resize back to a wider viewport never sticks.
            const width = scroller.clientWidth + left.offsetWidth + right.offsetWidth;
            const overflow = width > 0 && scroller.scrollWidth > width + 1;
            const focused = document.activeElement;
            left.hidden = right.hidden = !overflow;
            if (overflow) update();
            else if (focused === left || focused === right) focus(firstControl(scroller));
        };
    }

    strip.id ||= 'editor-toolstrip';
    const fitTools = scrollable(strip, 'tools');
    const measureTabs = scrollable(tabList, 'tabs');

    function fitTabs() {
        measureTabs();
        if (selected) reveal(tabList, selected.control);
    }

    function revealFocus(target) {
        if (pointerTarget?.contains(target) || target.contains?.(pointerTarget)) return;
        // A floating menu can extend past the strip. Scrolling the strip to its
        // focused item can push the trigger out of view and dismiss the menu.
        if (target.closest?.('[popover], #word-style-gallery[data-expanded]')) return;
        reveal(strip, target);
        reveal(tabList, target);
    }

    function setPanelOpen(panel, open) {
        // App menus are mounted only while open. Keep the same accessibility
        // lifecycle for a menu that owns permanent native controls.
        if (panel.matches('.editor-ribbon-menu')) {
            if (open) panel.setAttribute('role', 'menu');
            else panel.removeAttribute('role');
            for (const item of panel.querySelectorAll('button, a')) {
                if (open) item.setAttribute('role', panel === layouts ? 'menuitemradio' : 'menuitem');
                else item.removeAttribute('role');
            }
        }
        panel.hidden = !open;
    }

    function closePanel(restoreFocus = false) {
        if (!activePanel) return;
        const { trigger, panel, observer, size } = activePanel;
        activePanel = undefined;
        observer.disconnect();
        size?.disconnect();
        setPanelOpen(panel, false);
        trigger.setAttribute('aria-expanded', 'false');
        commands.sync();
        if (restoreFocus) {
            const placement = anchor(trigger);
            if (available(placement)) focus(placement);
        }
    }

    function positionPanel() {
        if (!activePanel) return;
        const { trigger, panel } = activePanel;
        const placement = anchor(trigger);
        const bounds = placement.getBoundingClientRect();
        const clip = strip.getBoundingClientRect();
        if (strip.contains(placement) && clip.width && (bounds.right <= clip.left || bounds.left >= clip.right)) {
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
        panel.style.maxWidth = width + 'px';
        panel.style.maxHeight = height + 'px';
        const size = panel.getBoundingClientRect();
        const below = bounds.bottom + 5;
        const above = bounds.top - size.height - 5;
        const x = panel === layouts ? bounds.right - size.width : bounds.left;
        const y = below + size.height > top + height && above >= top ? above : below;
        panel.style.left = Math.max(left, Math.min(x, left + width - size.width)) + 'px';
        panel.style.top = Math.max(top, Math.min(y, top + height - size.height)) + 'px';
    }

    function openPanel(trigger) {
        if (disabled(trigger) || !available(anchor(trigger)) || trigger.getAttribute('aria-expanded') !== 'false') return;
        const panel = document.getElementById(trigger.getAttribute('aria-controls'));
        if (panel?.parentElement !== toolbar || !panel.hidden || !panel.matches('.editor-tool-panel, .editor-ribbon-menu')) return;
        closePanel();

        const panelAttributes = ['aria-busy', 'aria-controls', 'aria-disabled', 'aria-expanded', 'class', 'disabled', 'hidden', 'id', 'inert', 'style'];
        const observed = new Set();

        function observePath(root) {
            for (let node = root; node; node = node.parentNode) {
                if (observed.has(node)) break;
                observed.add(node);
                observer.observe(node, node.nodeType === Node.ELEMENT_NODE
                    ? { childList: node !== root, attributes: true, attributeFilter: panelAttributes }
                    : { childList: true });
            }
        }

        function checkAvailability() {
            if (!toolbar.isConnected || !toolbar.contains(trigger) || panel.parentElement !== toolbar ||
                disabled(trigger) || !available(anchor(trigger)) || !visible(panel) ||
                trigger.getAttribute('aria-expanded') !== 'true' || trigger.getAttribute('aria-controls') !== panel.id) {
                closePanel();
            }
        }

        const observer = new MutationObserver(checkAvailability);
        const size = typeof ResizeObserver === 'function' ? new ResizeObserver(positionPanel) : undefined;
        activePanel = { trigger, panel, observer, size };
        trigger.setAttribute('aria-expanded', 'true');
        setPanelOpen(panel, true);
        commands.sync();
        checkAvailability();
        if (activePanel?.panel !== panel) return;
        positionPanel();
        if (!activePanel) return;
        for (const root of [trigger, anchor(trigger), panel, ...(commands.references.get(controlId(trigger)) ?? [])]) {
            if (root) observePath(root);
        }
        size?.observe(panel);
        const control = firstControl(panel);
        if (!control && !panel.hasAttribute('tabindex')) panel.tabIndex = -1;
        focus(control ?? panel);
    }

    function panelTrigger(target) {
        return target.closest('button[data-tool-panel][aria-controls], button[data-editor-menu]');
    }

    function insidePanel(target) {
        if (!activePanel) return false;
        const { trigger, panel } = activePanel;
        return trigger.contains(target) || panel.contains(target) || anchor(trigger).contains(target);
    }

    toolbar.addEventListener('click', event => {
        const trigger = panelTrigger(event.target);
        if (trigger) {
            if (activePanel?.trigger === trigger) closePanel(true);
            else openPanel(trigger);
        } else if (activePanel?.panel.matches('.editor-ribbon-menu') && activePanel.panel.contains(event.target) &&
            event.target.closest('button, a')) {
            closePanel(activePanel.panel.contains(document.activeElement));
        }
    });

    function nextControl(controls, target, key) {
        if (key === 'Home') return controls[0];
        if (key === 'End') return controls.at(-1);
        const step = key === 'ArrowRight' || key === 'ArrowDown' ? 1 : -1;
        return controls[(controls.indexOf(target) + step + controls.length) % controls.length];
    }

    function handleToolKeys(event) {
        if (event.isComposing || document.body.classList.contains('presenting')) return;
        const { target, key } = event;
        if (directionKeys.includes(key)) event.stopPropagation();
        if (event.defaultPrevented) return;
        if (key === 'Escape') {
            if (insidePanel(target)) closePanel(true);
            else if (visible(previousEditor)) focusEditor(previousEditor);
            else return;
            event.preventDefault();
            event.stopPropagation();
            return;
        }
        const menu = target.closest('.editor-ribbon-menu');
        if (menu && key === 'Tab') {
            closePanel(true);
            return;
        }
        if (event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
        const horizontal = ['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(key);
        if (menu && ['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(key)) {
            const items = [...menu.querySelectorAll('button, a')].filter(available);
            event.preventDefault();
            nextControl(items, target, key)?.focus();
        } else if (tabList.contains(target) && horizontal) {
            const items = [...tabList.children].filter(item => !item.hidden);
            const next = nextControl(items, target, key);
            event.preventDefault();
            select(next.dataset.tab);
            focus(next);
        } else if (tabList.contains(target) && key === 'ArrowDown') {
            event.preventDefault();
            focus(firstControl(strip));
        } else if (key === 'ArrowDown' || key === 'ArrowUp') {
            if (key === 'ArrowDown' && target.matches('button[data-command-ref]')) {
                const source = commands.get(target.dataset.commandRef);
                if (source?.node.matches('[data-tool-panel], [aria-haspopup="menu"]')) {
                    event.preventDefault();
                    if (!event.repeat) target.click();
                    return;
                }
            }
            const trigger = panelTrigger(target);
            if (!trigger || !available(trigger) || key === 'ArrowUp' && !trigger.hasAttribute('data-editor-menu')) return;
            event.preventDefault();
            if (trigger === activePanel?.trigger) focus(firstControl(activePanel.panel) ?? activePanel.panel);
            else openPanel(trigger);
            if (key === 'ArrowUp' && activePanel) {
                [...activePanel.panel.querySelectorAll('button, a')].findLast(available)?.focus();
            }
        } else if (horizontal && target.matches('button') && strip.contains(target) &&
            !target.closest('[role="listbox"], [role="grid"], #word-style-gallery')) {
            const items = [...strip.querySelectorAll(focusable)].filter(node => node.tabIndex >= 0 && available(node));
            event.preventDefault();
            focus(nextControl(items, target, key));
        }
    }

    toolbar.addEventListener('keydown', handleToolKeys);
    historyGroup?.addEventListener('keydown', handleToolKeys);
    // Keep a text selection or formula draft intact while pointing at navigation.
    toolbar.addEventListener('mousedown', event => {
        if (event.button === 0 && event.target.closest('.editor-tab-bar, .editor-strip-scroll, #editor-ribbon-layout') &&
            editorContains(document.activeElement)) event.preventDefault();
    });
    document.addEventListener('pointerdown', event => {
        pointerTarget = event.target;
        tabbing = false;
        if (!insidePanel(event.target)) closePanel();
    }, true);
    for (const type of ['click', 'pointercancel']) {
        document.addEventListener(type, () => { pointerTarget = undefined; }, true);
    }
    document.addEventListener('keydown', event => {
        pointerTarget = undefined;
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
        if ((tabbing || activePanel?.panel.matches('.editor-ribbon-menu')) && !insidePanel(target)) closePanel();
    });

    // Let editor key handlers update selection before moving focus to the toolbar.
    document.addEventListener('keydown', event => {
        const { target } = event;
        if (event.defaultPrevented || event.isComposing || !event.altKey || event.ctrlKey || event.metaKey ||
            event.shiftKey || event.key !== 'F10' || !editorContains(target) || !visible(target) ||
            document.querySelector('dialog[open]') || document.body.classList.contains('presenting')) return;
        const control = firstControl(strip) ?? selected?.control;
        if (!available(control)) return;
        event.preventDefault();
        previousEditor = target;
        // A modified shortcut after a pointer click may leave the browser in
        // pointer mode. Show the keyboard destination immediately.
        control.focus({ preventScroll: true, focusVisible: true });
    });

    function resize() {
        applyLayout();
        fitTabs();
        fitTools();
        positionPanel();
        if (document.activeElement) revealFocus(document.activeElement);
    }

    select('Home');
    window.addEventListener('resize', resize);
    window.addEventListener('scroll', positionPanel, { passive: true });
    window.visualViewport?.addEventListener('resize', positionPanel);
    window.visualViewport?.addEventListener('scroll', positionPanel);
    if (typeof ResizeObserver === 'function') {
        const size = new ResizeObserver(resize);
        size.observe(strip);
        size.observe(tabList);
        for (const panel of strip.children) size.observe(panel);
    }
    resize();
})();
