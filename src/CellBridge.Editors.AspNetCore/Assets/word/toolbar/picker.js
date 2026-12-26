import { byId, setControlAttribute, toolstrip } from '../controls.js';
import { view } from '../session.js';

// Keep focus on the combobox while ProseMirror holds the document selection.
export function toolbarPicker(trigger, apply, columns = 1, action = null) {
    const list = byId(trigger.getAttribute('aria-controls'));
    const popup = list.closest('.toolbar-popup');
    const options = [...list.children];
    const enabled = option => option && option.getAttribute('aria-disabled') !== 'true';
    let active;

    function setSelected(matches) {
        const selected = options.find(matches);
        for (const option of options) setControlAttribute(option, 'aria-selected', option === selected);
        if (trigger.disabled) close();
        return selected;
    }

    function activate(option) {
        if (popup.hidden || !enabled(option)) return;
        active?.classList.remove('highlighted');
        active = option;
        option.classList.add('highlighted');
        trigger.setAttribute('aria-activedescendant', option.id);
        option.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
    }

    function position() {
        if (popup.hidden) return;
        const { left, right, bottom, top } = trigger.getBoundingClientRect();
        const strip = toolstrip.getBoundingClientRect();
        if (trigger.closest('[hidden]') || (strip.width && (right <= strip.left || left >= strip.right))) {
            close();
            return;
        }
        // The listbox lives outside the scrolling strip. Anchor it to the visible part of the trigger.
        const below = window.innerHeight - bottom - 13;
        const above = top - 13;
        const flip = popup.scrollHeight > below && above > below;
        popup.style.left = `${Math.max(8, Math.min(Math.max(left, strip.left), window.innerWidth - popup.offsetWidth - 8))}px`;
        popup.style.top = flip ? '' : `${bottom + 5}px`;
        popup.style.bottom = flip ? `${window.innerHeight - top + 5}px` : '';
        popup.style.maxHeight = `${Math.max(0, flip ? above : below)}px`;
    }

    function open() {
        if (trigger.disabled) return;
        trigger.focus();
        popup.hidden = false;
        trigger.setAttribute('aria-expanded', 'true');
        position();
        activate(list.querySelector('[aria-selected="true"]') ?? options.find(enabled));
    }

    function close() {
        popup.hidden = true;
        trigger.setAttribute('aria-expanded', 'false');
        trigger.removeAttribute('aria-activedescendant');
    }

    function choose(option) {
        if (trigger.disabled || !enabled(option)) return;
        close();
        apply(option);
        view.focus();
    }

    const steps = { ArrowDown: columns, ArrowUp: -columns, ArrowRight: 1, ArrowLeft: -1 };
    trigger.addEventListener('click', () => popup.hidden ? open() : close());
    trigger.addEventListener('keydown', event => {
        if (event.isComposing || event.ctrlKey || event.metaKey || trigger.disabled) return;
        const { key } = event;
        if (key === 'Escape' && !popup.hidden) {
            close();
            event.stopPropagation();
        } else if (key === 'Tab' && !popup.hidden && action && !event.shiftKey) {
            action.focus();
        } else if (key === 'Enter' || key === ' ') {
            if (popup.hidden) open();
            else if (enabled(active)) choose(active);
            else action?.focus();
        } else if (key === 'Home' || key === 'End' || Object.hasOwn(steps, key)) {
            const opening = popup.hidden;
            if (opening) open();
            const available = options.filter(enabled);
            if (key === 'Home') activate(available[0]);
            else if (key === 'End') activate(available.at(-1));
            else if (!opening) {
                const index = Math.max(0, Math.min(available.length - 1, available.indexOf(active) + steps[key]));
                activate(available[index]);
            }
        } else {
            return;
        }
        event.preventDefault();
    });
    list.addEventListener('mousedown', event => event.preventDefault());
    list.addEventListener('click', event => {
        const option = event.target.closest('[role="option"]');
        if (option && !popup.hidden) choose(option);
    });
    action?.addEventListener('keydown', event => {
        if (event.key === 'Escape') {
            close();
            trigger.focus();
            event.preventDefault();
            event.stopPropagation();
        } else if (event.key === 'Tab' && event.shiftKey) {
            trigger.focus();
            event.preventDefault();
        }
    });
    function dismiss(event) {
        if (!popup.hidden && !trigger.contains(event.target) && !popup.contains(event.target)) close();
    }
    document.addEventListener('pointerdown', dismiss, true);
    document.addEventListener('focusin', dismiss);
    toolstrip.addEventListener('scroll', position);
    window.addEventListener('resize', position);
    return { setSelected, close };
}
