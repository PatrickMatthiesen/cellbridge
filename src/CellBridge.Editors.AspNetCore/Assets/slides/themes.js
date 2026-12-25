import { byId } from './dom.js';
import { canOpenSlidePanel, objectCommandBlocked } from './guards.js';
import { bindToolbarMenu } from './menus.js';
import { model } from './state.js';
import { objectMessage } from './status.js';

function swatches(colors) {
    const preview = document.createElement('span');
    for (const color of colors) {
        const sample = document.createElement('span');
        sample.style.backgroundColor = color;
        preview.append(sample);
    }
    return preview;
}

export function paletteActions(runEdit) {
    const deck = model.deck;
    const slide = deck.slides[model.index];
    if (!slide || byId('theme-colors').disabled) return [];
    return deck.themePalettes.map(({ id, name, colors }) => {
        const current = deck.slides.every(item =>
            colors.every((color, index) => color === item.themeColors?.[index]));
        return {
            id: 'theme-' + id, label: name, current,
            title: current ? 'Current theme colors' : 'Apply ' + name + ' to theme colors on all slides',
            colors,
            run() {
                if (current || deck !== model.deck || slide !== deck.slides[model.index] || !canOpenSlidePanel()) return;
                const reason = objectCommandBlocked();
                if (reason) return objectMessage(reason, true);
                void runEdit({ kind: 'themeColors', slideId: slide.slideId, type: id });
            },
        };
    });
}

export function bindThemes(runEdit) {
    bindToolbarMenu(byId('theme-colors'), 'slide-theme-gallery', () =>
        paletteActions(runEdit).map(item => ({ ...item, preview: swatches(item.colors) })), 2);
}
