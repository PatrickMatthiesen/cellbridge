// Each editor already applies its own zoom presets and can reject a change
// while an edit is in progress. Route the slider, steps and Fit through it.
export function bindZoom(select, apply, fitScale) {
    const group = document.createElement('div');
    group.className = 'editor-zoom';
    group.setAttribute('role', 'group');
    group.setAttribute('aria-label', select.getAttribute('aria-label'));
    select.replaceWith(group);

    const levels = [...select.options].map(option => Number(option.value)).filter(value => value > 0);
    // Sheets uses percentages, Word and Slides use scale factors.
    const unit = levels.includes(100) ? 1 : 100;
    const fitWidth = select.querySelector('[value="fit-width"]');
    const slider = document.createElement('input');
    slider.type = 'range';
    slider.id = 'zoom-slider';
    slider.setAttribute('aria-label', 'Zoom level');
    const minimum = Math.round(levels[0] * unit);
    slider.min = minimum;
    slider.max = Math.round(levels.at(-1) * unit);
    const readout = document.createElement('span');
    readout.className = 'editor-zoom-value';
    const percent = document.createElement('span');
    percent.setAttribute('aria-hidden', 'true');
    readout.append(select, percent);

    // Keep at most one extra value when the slider lands between presets.
    const custom = document.createElement('option');
    custom.hidden = true;
    let active = select.value;
    function setValue(value) {
        if (value !== fitWidth?.value && !levels.includes(Number(value))) {
            custom.value = value;
            custom.textContent = Math.round(Number(value) * unit) + '%';
            if (!custom.parentNode) select.append(custom);
        }
        select.value = value;
    }
    function choose(value) {
        if (select.disabled || value == null || String(value) === select.value) return;
        setValue(String(value));
        select.dispatchEvent(new Event('change', { bubbles: true }));
    }
    function scale() {
        return Number(select.value) || fitScale?.() || 1;
    }
    function neighbor(higher) {
        const current = scale();
        return higher ? levels.find(value => value > current) : levels.findLast(value => value < current);
    }
    function button(id, title, label, run) {
        const node = document.createElement('button');
        node.type = 'button';
        node.id = 'zoom-' + id;
        node.setAttribute('aria-label', title);
        node.title = title;
        node.textContent = label;
        node.addEventListener('click', run);
        return node;
    }

    const less = button('out', 'Zoom out', '−', () => choose(neighbor(false)));
    const more = button('in', 'Zoom in', '+', () => choose(neighbor(true)));
    const fit = button('fit', fitWidth ? 'Fit width' : unit === 1 ? 'Fit worksheet' : 'Fit slide', 'Fit', () => {
        if (fitWidth) choose(fitWidth.value);
        else {
            const target = fitScale?.() || 100 / unit;
            choose(Math.min(levels.at(-1), Math.max(levels[0], Math.floor(target))));
        }
    });
    group.append(less, slider, more, readout, fit);

    function sync() {
        const value = Math.round(scale() * unit);
        const label = value + '%';
        if (percent.textContent !== label) percent.textContent = label;
        // A narrow page can fit below the first preset. Keep the thumb and
        // keyboard increments aligned with the actual displayed percentage.
        if (select.value === fitWidth?.value) slider.min = Math.min(minimum, value);
        if (slider.valueAsNumber !== value) slider.value = value;
        slider.setAttribute('aria-valuetext', label);
        setDisabled(less, select.disabled || !neighbor(false));
        setDisabled(more, select.disabled || !neighbor(true));
        setDisabled(slider, select.disabled);
        setDisabled(fit, select.disabled);
    }
    function setDisabled(control, disabled) {
        if (control.disabled !== disabled) control.disabled = disabled;
    }
    slider.addEventListener('input', () => choose(slider.valueAsNumber / unit));
    select.addEventListener('change', () => {
        if (select.disabled || !select.value || apply(select.value) === false) setValue(active);
        else active = select.value;
        sync();
    });
    sync();
    return sync;
}
