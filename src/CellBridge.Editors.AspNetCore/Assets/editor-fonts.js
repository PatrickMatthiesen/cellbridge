const families = [
    'Aptos', 'Aptos Display', 'Arial', 'Calibri', 'Cambria', 'Consolas', 'Courier New',
    'Georgia', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana',
];

function bindTypeahead(menu, currentIndex) {
    const buttons = [...menu.querySelectorAll('button')];
    if (currentIndex >= 0) {
        buttons[currentIndex].setAttribute('aria-current', 'true');
        buttons[currentIndex].focus();
    }
    let prefix = '';
    let lastKey = 0;
    menu.addEventListener('keydown', event => {
        if (event.defaultPrevented || event.isComposing || event.altKey || event.ctrlKey || event.metaKey ||
            event.key.length !== 1) return;
        event.preventDefault();
        const key = event.key.toLowerCase();
        if (event.timeStamp - lastKey > 700 || prefix === key) prefix = '';
        lastKey = event.timeStamp;
        prefix += key;
        const index = buttons.indexOf(document.activeElement) + (prefix.length === 1 ? 1 : 0);
        const ordered = [...buttons.slice(index), ...buttons.slice(0, index)];
        ordered.find(button => button.getAttribute('aria-label').toLowerCase().startsWith(prefix))?.focus();
    });
}

export function bindFontPicker(field, resetLabel, prepare) {
    const button = field.parentElement.querySelector('button');
    const id = field.id + '-menu';
    const select = field instanceof HTMLSelectElement;
    if (select) {
        const group = field.querySelector('optgroup:last-child') ?? field;
        for (const name of families) group.append(new Option(name, name));
        // Keep native keyboard navigation and typeahead on the select itself.
        field.addEventListener('mousedown', event => {
            if (event.button === 0 && window.CellBridgeMenu) event.preventDefault();
        });
        field.addEventListener('click', event => {
            if (!window.CellBridgeMenu) return;
            event.preventDefault();
            button.click();
        });
    }

    function change(value) {
        field.focus({ preventScroll: true });
        if (value === field.value) return;
        field.value = value;
        field.dispatchEvent(new Event('change', { bubbles: true }));
    }

    function open() {
        const menu = window.CellBridgeMenu;
        if (!menu || button.disabled || field.disabled) return;
        if (button.getAttribute('aria-expanded') === 'true') return menu.close(true);
        const choose = prepare ? prepare() : change;
        if (!choose) return;
        const mixed = select ? field.selectedOptions[0]?.disabled : field.placeholder === 'Mixed' && !field.value;
        const current = mixed ? undefined : field.value;
        const names = ['', ...families];
        if (current && !families.includes(current)) names.splice(1, 0, current);
        const item = name => ({
            label: name || resetLabel, icon: name === current ? '✓' : ' ',
            run() {
                if (!button.disabled && !field.disabled) choose(name);
            },
        });
        menu.open({
            id, anchor: button, positionAnchor: field.parentElement, label: button.getAttribute('aria-label'),
            items: names.map(item),
            onClose: () => button.setAttribute('aria-expanded', 'false'),
        });
        const popup = document.getElementById(id);
        if (!popup) return;
        button.setAttribute('aria-expanded', 'true');
        bindTypeahead(popup, names.indexOf(current));
    }

    button.addEventListener('click', open);
    button.addEventListener('keydown', event => {
        if (event.key !== 'ArrowDown' || event.isComposing || event.ctrlKey || event.metaKey) return;
        event.preventDefault();
        open();
    });
}
