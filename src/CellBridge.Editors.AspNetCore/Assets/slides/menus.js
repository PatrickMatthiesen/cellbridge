import { svgElement } from './drawing.js';

export const commandModifier = /Mac|iPhone|iPad/.test(navigator.platform) ? 'Meta+' : 'Control+';

export function bindToolbarMenu(button, id, items, columns = 1) {
    function toggle(event) {
        const menu = window.CellBridgeMenu;
        if (!menu || button.disabled || event.defaultPrevented) return;
        if (button.getAttribute('aria-expanded') === 'true') {
            event.preventDefault();
            menu.close(true);
            return;
        }
        menu.close();
        button.setAttribute('aria-expanded', 'true');
        menu.open({
            anchor: button, id, label: button.getAttribute('aria-label'), items: items(), event, columns,
            onClose: () => button.setAttribute('aria-expanded', 'false'),
        });
    }
    bindToolbarMenuTrigger(button, toggle);
}

export function bindToolbarMenuTrigger(button, toggle) {
    button.addEventListener('click', toggle);
    button.addEventListener('keydown', event => {
        if (event.key === 'ArrowDown' && !event.defaultPrevented && !event.altKey && !event.ctrlKey &&
            !event.metaKey && !event.shiftKey && !event.isComposing && !event.repeat) toggle(event);
    });
}

export function isContextMenuKey(event) {
    return !event.defaultPrevented && !event.isComposing && !event.repeat &&
        !event.altKey && !event.ctrlKey && !event.metaKey &&
        (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10');
}

export function menuIcon(path) {
    const svg = svgElement('svg', { viewBox: '0 0 24 24', 'aria-hidden': 'true' });
    svg.append(svgElement('path', { d: path }));
    return svg;
}
