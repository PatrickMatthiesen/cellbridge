(() => {
    'use strict';

    const heading = document.querySelector('.masthead > .editor-heading');
    const toolbar = document.querySelector('.editor-toolbar[data-editor]');
    const registry = window.CellBridgeRibbon?.commands;
    if (!heading || !toolbar || !registry) return;

    const editor = toolbar.dataset.editor;
    const schemeKey = 'cellbridge.shortcuts';
    const recentKey = 'cellbridge.commands.' + editor;
    const mac = /Mac|iPhone|iPad/.test(navigator.platform);
    const modifier = mac ? 'Meta' : 'Control';
    const keyNames = { Control: 'Ctrl', Meta: '⌘', Alt: mac ? '⌥' : 'Alt', Escape: 'Esc' };
    const shortcuts = 'Control+Shift+p Meta+Shift+p Alt+q Alt+/';
    const concealed = '[hidden], [inert], [aria-hidden="true"]';

    function read(key) {
        try { return localStorage.getItem(key); } catch { return null; }
    }

    function write(key, value) {
        try { localStorage.setItem(key, value); } catch { /* Keep this tab usable without storage. */ }
    }

    function recentIds() {
        try {
            const ids = JSON.parse(read(recentKey));
            if (Array.isArray(ids)) return ids.filter(id => typeof id === 'string').slice(0, 3);
        } catch { /* Ignore malformed preferences. */ }
        return [];
    }

    let modern = read(schemeKey) === 'modern';
    let recent = recentIds();
    let returnTarget;
    let composing;
    let commands = [];
    let suggestions = [];
    let matches = [];
    let index = -1;

    function commandKey(event, letter) {
        return (event.ctrlKey || event.metaKey) && !event.altKey && !event.isComposing && event.keyCode !== 229 &&
            (event.key.toLowerCase() === letter || event.code === 'Key' + letter.toUpperCase());
    }

    window.CellBridgeCommands = {
        isLinkShortcut: event => commandKey(event, 'k') && event.shiftKey === modern,
        get linkShortcut() {
            const suffix = modern ? '+Shift+K' : '+K';
            const aria = suffix.replace('K', 'k');
            return { label: keyNames[modifier] + suffix, aria: 'Control' + aria + ' Meta' + aria, shortcut: modifier + suffix };
        }
    };

    function element(tag, className, value) {
        const node = document.createElement(tag);
        if (className) node.className = className;
        if (value) node.textContent = value;
        return node;
    }

    function glyph(source) {
        if (!source?.cloneNode) {
            return window.CellBridgeIcons?.create(source || 'action') ?? element('span');
        }
        const icon = source.cloneNode(true);
        icon.removeAttribute('id');
        icon.querySelectorAll('[id]').forEach(node => node.removeAttribute('id'));
        icon.setAttribute('aria-hidden', 'true');
        return icon;
    }

    function keyParts(keys) {
        return keys.split('+').map(part => keyNames[part] ?? (part.length === 1 ? part.toUpperCase() : part));
    }

    function keycaps(keys) {
        return keyParts(keys).map(key => element('kbd', null, key));
    }

    const trigger = element('button', 'editor-command-trigger');
    trigger.type = 'button';
    trigger.setAttribute('aria-label', 'Search tools');
    trigger.setAttribute('aria-haspopup', 'dialog');
    trigger.setAttribute('aria-expanded', 'false');
    trigger.setAttribute('aria-controls', 'editor-command-panel');
    const hint = element('span', 'editor-command-hint');
    hint.setAttribute('aria-hidden', 'true');
    trigger.append(glyph('search'), element('span', 'editor-command-label', 'Search tools and actions...'), hint);
    heading.after(trigger);

    const panel = element('dialog', 'editor-command-panel');
    panel.id = 'editor-command-panel';
    panel.hidden = true;
    panel.setAttribute('aria-label', 'Command palette');
    const header = element('div', 'editor-command-header');
    const input = element('input', 'editor-command-input');
    input.type = 'text';
    input.placeholder = 'Search commands, headings, sheets, slides…';
    input.autocomplete = 'off';
    input.spellcheck = false;
    input.autofocus = true;
    input.setAttribute('role', 'combobox');
    input.setAttribute('aria-label', 'Search commands and navigate');
    input.setAttribute('aria-autocomplete', 'list');
    input.setAttribute('aria-expanded', 'false');
    input.setAttribute('aria-controls', 'editor-command-results');
    const dismiss = element('button', 'editor-command-close');
    dismiss.type = 'button';
    dismiss.setAttribute('aria-label', 'Close command palette');
    dismiss.append(glyph('close'));
    header.append(glyph('search'), input, dismiss);
    const list = element('div', 'editor-command-results');
    list.id = 'editor-command-results';
    list.setAttribute('role', 'listbox');
    list.setAttribute('aria-label', 'Commands and destinations');
    const status = element('div', 'editor-command-status');
    status.setAttribute('role', 'status');
    const footer = element('div', 'editor-command-footer');
    const guide = element('div', 'editor-command-guide');
    guide.setAttribute('aria-hidden', 'true');
    for (const [keys, label] of [['↑+↓', 'Navigate'], ['Enter', 'Select'], ['Esc', 'Close']]) {
        const step = element('span');
        step.append(...keycaps(keys), element('span', null, label));
        guide.append(step);
    }
    const schemes = element('div', 'editor-command-schemes');
    schemes.setAttribute('role', 'group');
    schemes.setAttribute('aria-label', 'Shortcut scheme');
    schemes.append(glyph('keyboard'), element('span', 'editor-shortcut-label', 'Shortcuts'));
    for (const name of ['Office', 'Modern']) {
        const button = element('button', null, name);
        button.type = 'button';
        button.dataset.scheme = name.toLowerCase();
        button.addEventListener('click', () => {
            write(schemeKey, button.dataset.scheme);
            setScheme(button.dataset.scheme);
            focus(input);
        });
        schemes.append(button);
    }
    footer.append(guide, schemes);
    panel.append(header, list, status, footer);
    // Keep the search field in the workbook's tool group so that moving focus
    // to the top layer doesn't commit a formula draft.
    (editor === 'workbook' ? toolbar : document.body).append(panel);

    function setScheme(value) {
        const previous = modern;
        modern = value === 'modern';
        const primary = modifier + (modern ? '+K' : '+Shift+P');
        hint.replaceChildren(...keycaps(primary));
        trigger.title = 'Search tools (' + keyParts(primary).join('+') + ', ' +
            (modern ? keyNames[modifier] + '+Shift+P, ' : '') + (mac ? '⌥+Q, ⌥+/' : 'Alt+Q, Alt+/') + ')';
        trigger.setAttribute('aria-keyshortcuts', (modern ? 'Control+k Meta+k ' : '') + shortcuts);
        for (const button of schemes.querySelectorAll('button')) {
            const isModern = button.dataset.scheme === 'modern';
            button.setAttribute('aria-pressed', String(isModern === modern));
            const mod = keyNames[modifier];
            button.title = isModern ? 'Search with ' + mod + '+K. Insert a link with ' + mod + '+Shift+K.'
                : 'Search with ' + mod + '+Shift+P. Insert a link with ' + mod + '+K.';
        }
        if (previous !== modern) {
            document.dispatchEvent(new Event('editorcommandschemechange'));
            if (!panel.hidden) refresh();
        }
    }

    setScheme(modern ? 'modern' : 'office');
    window.addEventListener('storage', event => {
        if (event.key === null || event.key === schemeKey) setScheme(read(schemeKey));
        if (event.key === null || event.key === recentKey) {
            recent = recentIds();
            if (!panel.hidden) render();
        }
    });

    function blocked() {
        return document.body.classList.contains('presenting') || document.querySelector('dialog[open]:not(#editor-command-panel)');
    }

    function visible(node) {
        return node?.isConnected && !node.closest(concealed) &&
            node.getClientRects().length > 0 && getComputedStyle(node).visibility === 'visible';
    }

    function disabled(node) {
        return node.matches(':disabled') || Boolean(node.closest('[aria-disabled="true"]'));
    }

    const insertionLabels = {
        'insert-shape': 'Insert shape', 'insert-table': 'Insert table',
        'insert-image': 'Insert picture', 'insert-text-box': 'Insert text box',
    };

    const aliases = {
        'editor-theme-system': 'appearance system theme automatic match device',
        'editor-theme-light': 'appearance light mode theme',
        'editor-theme-dark': 'appearance dark mode theme',
        'switch-background': 'appearance paper page preview white dark mode',
        'ribbon-classic': 'layout ribbon classic stacked rows',
        'ribbon-single-line': 'layout ribbon single line compact',
        'keyboard-shortcuts': 'hotkeys key bindings help',
        'document-info': 'file details properties information',
        'version-history': 'revision history restore previous versions open older copy',
        'download-copy': 'export download file save as local copy',
        'word-link': 'link hyperlink url website insert edit',
        'word-contents': 'toc insert update refresh references rebuild headings',
        'word-contents-options': 'toc manage page numbers labels targets reorder headings',
        'slide-link': 'link hyperlink url website insert edit',
        hyperlink: 'link hyperlink url website insert edit',
        bullets: 'bulleted list unordered', 'bullet-list': 'bullets unordered',
        numbering: 'numbered list ordered', 'ordered-list': 'numbering',
        'insert-page-break': 'new page break split',
        'notes-toggle': 'speaker notes presenter',
        'presenter-view': 'present slideshow audience speaker notes timer window',
        'insert-chart': 'insert chart graph column bar line pie data',
        'theme-colors': 'design palette slide theme colours accent',
        'align-objects': 'distribute horizontal vertical space evenly',
        'cell-note': 'comment annotate notes',
        'insert-table': 'add insert table', 'insert-text-box': 'add insert text box',
        'insert-shape': 'insert shape add rectangle arrow line circle draw on slide',
        'insert-image': 'add insert image photo picture', 'word-insert-picture': 'image photo',
        'duplicate-slide': 'copy clone slide', 'duplicate-object': 'copy clone shape',
        'filter-view': 'filter rows autofilter saved personal', 'named-ranges': 'define name range',
        'paste-transpose': 'paste special swap rows columns',
        'clear-auto-filter-criteria': 'show all rows reset autofilter',
        print: 'print preview worksheet selection pdf',
        'number-format': 'format cells currency percent dates',
        'formula-functions': 'fx function formula syntax help insert',
        'word-page-setup': 'page setup layout orientation margins paper size',
        'clear-format': 'remove reset formatting', 'format-painter': 'copy formatting',
        'find-toggle': 'search replace', find: 'search',
    };

    function controlIcon(label) {
        if (/column/i.test(label)) return 'column';
        if (/\brow/i.test(label)) return 'row';
        if (/table|cells/i.test(label)) return 'table';
        if (/heading/i.test(label)) return 'heading';
        if (/font|style|text|normal|quote/i.test(label)) return 'type';
        return 'action';
    }

    function catalog() {
        // Editors supply context and navigation from their live models. Only
        // action IDs are eligible for persistence, never document destinations.
        const detail = { items: [], suggested: [], origin: returnTarget.node };
        document.dispatchEvent(new CustomEvent('editorcommands', { detail }));
        const result = [];
        for (const command of registry.values()) {
            const { id, node, opener } = command;
            if (!command.isDiscoverable()) continue;
            const label = Object.hasOwn(insertionLabels, id) ? insertionLabels[id] : command.label;
            if (!label) continue;
            const group = command.description;
            const locked = command.isDisabled();
            const reason = locked && (detail.reason?.(node) || (opener && detail.reason?.(opener)));
            const common = {
                node, command, disabled: locked, reason, description: group, title: node.title,
                icon: node.dataset.layout ? 'layout-' + node.dataset.layout : command.icon || controlIcon(label),
            };
            result.push({
                ...common, id, label, aliases: aliases[id], shortcut: command.shortcut, submenu: command.submenu,
                active: command.isActive(),
            });
            if (!node.matches('select')) continue;
            const seen = new Set();
            for (const option of node.options) {
                if (!registry.optionAvailable(option, node) || !option.label) continue;
                const description = [group, option.closest('optgroup')?.label].filter(Boolean).join(' · ');
                const key = option.label + '\n' + description;
                if (seen.has(key)) continue;
                seen.add(key);
                const safeValue = ['zoom', 'number-format', 'review-mode', 'align-horizontal', 'align-vertical'].includes(id);
                result.push({ ...common, option, label: label + ': ' + option.label, description,
                    id: safeValue ? id + ':' + option.value : undefined });
            }
        }
        suggestions = detail.suggested;
        return [...result, ...detail.items].filter(item => item.label).map(item => {
            const title = normalize(item.label);
            const keywords = normalize([item.aliases, item.navigate && item.description,
                item.shortcut && keyParts(item.shortcut).join('+')].filter(Boolean).join(' '));
            const secondary = normalize([item.description, item.title].filter(Boolean).join(' '));
            return { ...item, titleKey: title, keywords, secondary };
        });
    }

    function normalize(value) {
        return value.normalize('NFD').replace(/\p{Diacritic}/gu, '').toLowerCase().trim().replace(/\s+/g, ' ');
    }

    function groups(query) {
        const actions = commands.filter(item => !item.disabled && !item.navigate);
        if (!query) {
            const used = new Set();
            function pick(choices, count) {
                const picks = [];
                for (const key of choices) {
                    const item = key && actions.find(command => command.id === key || command.node === key);
                    if (item && !used.has(item)) {
                        used.add(item);
                        picks.push(item);
                        if (picks.length === count) break;
                    }
                }
                return picks;
            }
            const last = pick(recent, 3);
            const suggested = pick([...suggestions, 'find-toggle', 'find', 'download-copy', 'zoom'], 5);
            const navigate = commands.filter(item => item.navigate && !item.disabled);
            return [['Recent', last], ['Suggested', suggested], ['Navigate', navigate],
                ['Actions', actions.filter(item => !used.has(item) && !item.option)]];
        }
        const terms = query.split(' ');
        const ranked = [];
        const related = [];
        for (const item of commands) {
            const { titleKey, keywords, secondary } = item;
            const primary = term => titleKey.includes(term) || keywords.includes(term);
            if (!terms.every(primary)) {
                if (terms.every(term => primary(term) || secondary.includes(term))) related.push({ item, rank: 4 });
                continue;
            }
            const rank = titleKey === query ? 0 : titleKey.startsWith(query) ? 1 :
                terms.every(term => titleKey.includes(term)) ? 2 : 3;
            ranked.push({ item, rank });
        }
        if (!ranked.length) ranked.push(...related);
        ranked.sort((a, b) => a.rank - b.rank);
        const found = ranked.map(entry => entry.item);
        const navigation = found.filter(item => item.navigate && !item.disabled);
        const matches = found.filter(item => !item.navigate && !item.disabled);
        const sections = [['Actions', matches], ['Navigate', navigation]];
        if (found.find(item => !item.disabled)?.navigate) sections.reverse();
        return [...sections, ['Unavailable', found.filter(item => item.disabled)]];
    }

    function position() {
        if (panel.hidden) return;
        const viewport = window.visualViewport;
        const width = viewport?.width ?? (document.documentElement.clientWidth || window.innerWidth);
        const height = viewport?.height ?? (document.documentElement.clientHeight || window.innerHeight);
        input.placeholder = width <= 500 ? 'Search commands…' : 'Search commands, headings, sheets, slides…';
        const top = Math.max(8, Math.min(height * .14, (height - 460) / 2));
        panel.style.width = Math.max(0, Math.min(620, width - 20)) + 'px';
        panel.style.maxHeight = Math.max(0, Math.min(490, height - top - 12)) + 'px';
        panel.style.top = top + (viewport?.offsetTop ?? 0) + 'px';
        panel.style.left = width / 2 + (viewport?.offsetLeft ?? 0) + 'px';
    }

    function rowFor(command, i) {
        const { label, description, icon, shortcut, submenu, disabled, reason } = command;
        const row = element('div', 'editor-command-result');
        row.id = 'editor-command-result-' + i;
        row.setAttribute('role', 'option');
        row.setAttribute('aria-selected', 'false');
        row.dataset.index = String(i);
        if (disabled) row.setAttribute('aria-disabled', 'true');
        const text = element('div', 'editor-command-description');
        text.append(element('span', null, label));
        const subtitle = disabled ? reason || 'Unavailable for this selection.' : description;
        if (subtitle && subtitle !== label) text.append(element('small', null, subtitle));
        row.title = subtitle ? label + ' · ' + subtitle : label;
        row.append(glyph(icon), text);
        if (shortcut) {
            row.setAttribute('aria-keyshortcuts', shortcut);
            const keys = element('span', 'editor-command-keys');
            keys.setAttribute('aria-hidden', 'true');
            keys.append(...keycaps(shortcut));
            row.append(keys);
        } else if (submenu) row.append(glyph('chevron'));
        else if (command.active) {
            row.append(glyph('check'));
            row.setAttribute('aria-description', 'Active');
        }
        return row;
    }

    function selectMatch(next, scroll = false) {
        matches[index]?.row.setAttribute('aria-selected', 'false');
        index = next;
        const row = matches[index]?.row;
        if (row) {
            row.setAttribute('aria-selected', 'true');
            input.setAttribute('aria-activedescendant', row.id);
            if (scroll) row.scrollIntoView?.({ block: 'nearest' });
        } else input.removeAttribute('aria-activedescendant');
    }

    function render(reset = false) {
        const before = !reset && matches[index]?.command;
        const query = normalize(input.value);
        const fragment = document.createDocumentFragment();
        matches = [];
        for (const [label, items] of groups(query)) {
            if (!items.length) continue;
            const section = element('div', 'editor-command-group');
            section.setAttribute('role', 'group');
            section.setAttribute('aria-label', label);
            const title = element('div', 'editor-command-group-title', label);
            title.setAttribute('aria-hidden', 'true');
            section.append(title);
            for (const command of items) {
                const row = rowFor(command, matches.length);
                matches.push({ command, row });
                section.append(row);
            }
            fragment.append(section);
        }
        list.replaceChildren(fragment);
        const next = before ? matches.findIndex(({ command }) => !command.disabled &&
            (before.id ? command.id === before.id : command.node === before.node && command.option === before.option)) : -1;
        selectMatch(next >= 0 ? next : matches.findIndex(entry => !entry.command.disabled));
        list.hidden = !matches.length;
        input.setAttribute('aria-expanded', String(Boolean(matches.length)));
        status.textContent = matches.length ? '' : query ? 'No matching commands or destinations.' : 'Loading commands…';
        if (reset) list.scrollTop = 0;
    }

    function refresh() {
        commands = catalog();
        render();
    }

    const observer = new MutationObserver(changes => {
        if (!toolbar.isConnected) observer.disconnect();
        else if (blocked() || !visible(trigger)) close();
        else if (changes.some(change => !panel.contains(change.target) && !trigger.contains(change.target))) refresh();
    });

    function focus(node) {
        node.focus({ preventScroll: true });
    }

    function restore(target) {
        const { node } = target;
        if (!visible(node) || disabled(node)) {
            if (visible(trigger)) focus(trigger);
            return;
        }
        const request = new Event('requesteditorfocus', { bubbles: true, cancelable: true });
        if (node.dispatchEvent(request) && node !== document.activeElement) focus(node);
        if (target.start != null && target.value === node.value &&
            (node.selectionStart !== target.start || node.selectionEnd !== target.end)) {
            node.setSelectionRange(target.start, target.end, target.direction);
        }
    }

    function close(destination) {
        if (panel.hidden) return;
        observer.disconnect();
        const target = returnTarget;
        returnTarget = undefined;
        trigger.setAttribute('aria-expanded', 'false');
        if (panel.close) panel.close();
        else panel.open = false;
        panel.hidden = true;
        input.setAttribute('aria-expanded', 'false');
        input.removeAttribute('aria-activedescendant');
        list.replaceChildren();
        commands = suggestions = matches = [];
        if (!blocked()) {
            if (destination === 'origin') restore(target);
            else if (destination) focus(destination);
        }
    }

    function open() {
        if (!panel.hidden || blocked() || !visible(trigger)) return false;
        const node = document.activeElement;
        // These fields accept or discard pending values on blur.
        if (node === composing || node.matches('input[type="number"], .formula-bar input, #browser-page')) return false;
        returnTarget = {
            node: node === document.body ? trigger : node, value: node.value,
            start: node.selectionStart, end: node.selectionEnd, direction: node.selectionDirection,
        };
        trigger.setAttribute('aria-expanded', 'true');
        input.value = '';
        commands = catalog();
        panel.hidden = false;
        render(true);
        position();
        if (panel.showModal) panel.showModal();
        else panel.open = true;
        focus(input);
        observer.observe(document.body, {
            subtree: true, childList: true, attributes: true,
            attributeFilter: ['aria-busy', 'aria-checked', 'aria-controls', 'aria-disabled', 'aria-hidden', 'aria-keyshortcuts',
                'aria-label', 'aria-labelledby', 'aria-pressed', 'class', 'disabled', 'hidden', 'inert', 'open', 'title'],
        });
        return true;
    }

    function remember({ id, navigate }) {
        if (!id || navigate) return;
        recent = [id, ...recent.filter(key => key !== id)].slice(0, 3);
        write(recentKey, JSON.stringify(recent));
    }

    function run(command) {
        if (!command || command.disabled || blocked()) return;
        if (command.run) {
            // Resolve again in case a remote update or a selection change
            // invalidated a context target before the observer could run.
            const fresh = catalog().find(item => item.run && item.id === command.id);
            if (!fresh || fresh.disabled) {
                refresh();
                return;
            }
            close('origin');
            if (!blocked()) {
                remember(fresh);
                fresh.run();
            }
            return;
        }
        const { command: action, option } = command;
        if (!action.canExecute(option)) {
            refresh();
            return;
        }
        const anchored = action.opener || !option && (action.submenu || action.node.hasAttribute('aria-expanded'));
        close(anchored ? undefined : 'origin');
        if (!blocked() && action.execute(option)) remember(command);
    }

    trigger.addEventListener('mousedown', event => {
        if (event.button === 0) event.preventDefault();
    });
    trigger.addEventListener('click', () => panel.hidden ? open() : close('origin'));
    dismiss.addEventListener('click', () => close('origin'));
    panel.addEventListener('cancel', event => {
        event.preventDefault();
        close('origin');
    });
    panel.addEventListener('click', event => {
        if (event.target !== panel) return;
        const bounds = panel.getBoundingClientRect();
        if (event.clientX < bounds.left || event.clientX > bounds.right || event.clientY < bounds.top ||
            event.clientY > bounds.bottom) close('origin');
    });
    document.addEventListener('compositionstart', event => { composing = event.target; }, true);
    document.addEventListener('compositionend', event => {
        if (event.target === composing) composing = undefined;
    }, true);

    function paletteShortcut(event) {
        if (commandKey(event, 'p')) return event.shiftKey;
        if (modern && commandKey(event, 'k')) return !event.shiftKey;
        if (!event.altKey || event.ctrlKey || event.metaKey || event.getModifierState('AltGraph')) return false;
        // Option may produce another character. On ISO layouts '/' may need Shift.
        return event.key === '/' || !event.shiftKey &&
            (event.key.toLowerCase() === 'q' || event.code === 'KeyQ' || event.code === 'Slash');
    }

    // Capture before the editor handles Ctrl+K, Alt shortcuts or Escape.
    window.addEventListener('keydown', event => {
        if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || composing) return;
        if (event.target.closest?.('#editor-versions')) return;
        if (paletteShortcut(event)) {
            if (panel.hidden && (event.repeat || !open())) return;
            event.preventDefault();
            event.stopImmediatePropagation();
            if (!event.repeat) focus(input);
        } else if (!panel.hidden && event.key === 'Escape') {
            event.preventDefault();
            event.stopImmediatePropagation();
            close('origin');
        }
    }, true);

    input.addEventListener('input', () => render(true));
    panel.addEventListener('keyup', event => event.stopPropagation());
    panel.addEventListener('keydown', event => {
        // Keep the editor's Find command and the browser's Print shortcut.
        if (!event.shiftKey && (commandKey(event, 'f') || commandKey(event, 'p'))) {
            close('origin');
            return;
        }
        event.stopPropagation();
        if (event.defaultPrevented || event.isComposing || event.keyCode === 229 ||
            event.altKey || event.ctrlKey || event.metaKey || blocked()) return;
        if (event.key === 'Tab') {
            const stops = [input, dismiss, ...schemes.querySelectorAll('button')].filter(visible);
            const first = event.shiftKey ? stops.at(-1) : stops[0];
            const last = event.shiftKey ? stops[0] : stops.at(-1);
            if (event.target === last) {
                event.preventDefault();
                focus(first);
            }
        }
        if (event.target !== input) return;
        if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
            event.preventDefault();
            if (index < 0) return;
            const step = event.key === 'ArrowDown' ? 1 : -1;
            let next = index;
            do next = (next + step + matches.length) % matches.length;
            while (matches[next].command.disabled);
            selectMatch(next, true);
        } else if (event.key === 'Enter') {
            event.preventDefault();
            if (!event.repeat) run(matches[index]?.command);
        }
    });
    list.addEventListener('mousedown', event => {
        if (event.button === 0) event.preventDefault();
    });
    list.addEventListener('pointermove', event => {
        const row = event.target.closest('[role="option"]');
        if (row && event.pointerType !== 'touch' && !row.hasAttribute('aria-disabled') &&
            Number(row.dataset.index) !== index) selectMatch(Number(row.dataset.index));
    });
    list.addEventListener('click', event => {
        const row = event.target.closest('[role="option"]');
        if (row && !panel.hidden) run(matches[Number(row.dataset.index)]?.command);
    });
    document.addEventListener('pointerdown', event => {
        if (!panel.hidden && !panel.contains(event.target) && !trigger.contains(event.target)) close('origin');
    }, true);
    window.addEventListener('resize', position);
    window.visualViewport?.addEventListener('resize', position);
    window.visualViewport?.addEventListener('scroll', position);
})();
