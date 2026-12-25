// Use the same stepping and keyboard behavior in all editors. Each editor supplies
// its own presets and interprets "fit" against its page or slide dimensions.
export function bindZoom(select, apply, fitScale) {
    const group = document.createElement('div');
    group.className = 'editor-zoom';
    group.setAttribute('role', 'group');
    group.setAttribute('aria-label', select.getAttribute('aria-label'));
    select.replaceWith(group);

    const levels = Array.from(select.options, option => option.value).filter(value => Number(value) > 0);
    let active = select.value;
    function neighbor(higher) {
        const scale = Number(select.value) || fitScale?.() || 1;
        return higher ? levels.find(value => Number(value) > scale) :
            levels.findLast(value => Number(value) < scale);
    }
    function step(higher) {
        const button = document.createElement('button');
        button.type = 'button';
        button.id = higher ? 'zoom-in' : 'zoom-out';
        button.title = higher ? 'Zoom in' : 'Zoom out';
        button.setAttribute('aria-label', button.title);
        button.innerHTML = higher
            ? '<svg aria-hidden="true" viewBox="0 0 24 24"><path d="M5 12h14M12 5v14"/></svg>'
            : '<svg aria-hidden="true" viewBox="0 0 24 24"><path d="M5 12h14"/></svg>';
        button.addEventListener('click', () => {
            const value = neighbor(higher);
            if (!value || select.disabled) return;
            select.value = value;
            select.dispatchEvent(new Event('change', { bubbles: true }));
        });
        return button;
    }

    const less = step(false), more = step(true);
    group.append(less, select, more);
    function sync() {
        const atMin = select.disabled || !neighbor(false);
        const atMax = select.disabled || !neighbor(true);
        if (less.disabled !== atMin) less.disabled = atMin;
        if (more.disabled !== atMax) more.disabled = atMax;
    }
    select.addEventListener('change', () => {
        if (select.disabled || !select.value || apply(select.value) === false) select.value = active;
        else active = select.value;
        sync();
    });
    sync();
    return sync;
}
