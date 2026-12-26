import { drafts, editing, objectEditsAvailable } from '../access.js';
import { byId, controls, editStyle, toolstrip } from '../controls.js';
import { headingSizes } from '../document/format.js';
import { protectedPreview } from '../document/selection.js';
import { model } from '../document/sources.js';
import { view } from '../session.js';
import { stylePreview } from './style-fields.js';

export function sameDefinition(definition) {
    return JSON.stringify(nativeStyles.get(definition.id)) === JSON.stringify(definition);
}

export const styleGallery = byId('word-style-gallery');
export const styleGroup = styleGallery.parentElement;
const basicStyles = [...styleGallery.children];
for (const button of basicStyles) {
    button.dataset.preview = 'Aptos, ' + (headingSizes[button.dataset.style] ?? 12) + ' pt';
    button.title = 'Apply ' + button.textContent + ' style';
}
export let styleButtons = basicStyles;
export let nativeStyles = new Map();
export let currentStyle = styleButtons[0];
let galleryState;
export let protectedStyleBlock;

export function renderStyleGallery(styles) {
    if (styles.length === nativeStyles.size &&
        styles.every((style, index) => style.id === styleButtons[index].dataset.style && sameDefinition(style))) return;
    collapseStyleGallery();
    nativeStyles = new Map(styles.map(style => [style.id, style]));
    styleGallery.toggleAttribute('data-native', !!styles.length);
    editStyle.hidden = !styles.length;
    galleryState = null;
    currentStyle = null;
    if (!styles.length) {
        styleButtons = basicStyles;
        styleGallery.replaceChildren(...styleButtons);
        return;
    }
    const tiles = styles.map(style => {
        const tile = document.createElement('div');
        tile.className = 'word-style-tile';
        const button = document.createElement('button');
        button.type = 'button';
        button.dataset.style = style.id;
        // Only well-known commands have persistent IDs in the command palette.
        if (['Normal', 'Heading1', 'Heading2', 'Heading3', 'Quote'].includes(style.id)) {
            button.id = 'style-' + style.id.toLowerCase();
        }
        const label = /^Heading[1-9]$/.test(style.id) ? style.name.replace(/^heading ([1-9])$/, 'Heading $1') : style.name;
        button.title = button.ariaLabel = 'Apply ' + label + ' style';
        const { font, size } = style.paragraph ?? {};
        button.dataset.preview = [font, size && size + ' pt'].filter(Boolean).join(', ') || 'Default';
        const sample = document.createElement('span');
        sample.textContent = label;
        stylePreview(sample, style.paragraph, style.align);
        button.append(sample);
        const edit = editStyle.cloneNode(true);
        edit.removeAttribute('id');
        edit.removeAttribute('aria-expanded');
        edit.dataset.editStyle = style.id;
        edit.hidden = true;
        edit.tabIndex = -1;
        edit.title = edit.ariaLabel = 'Edit ' + label + ' style';
        tile.append(button, edit);
        return tile;
    });
    styleButtons = tiles.map(tile => tile.firstElementChild);
    styleGallery.replaceChildren(...tiles);
}

export function selectedStyleId(block) {
    const { key, style, layout } = block.attrs;
    if (!nativeStyles.size) return style;
    const source = model.sourceByKey.get(key);
    const saved = model.revision.layout.blocks[source]?.paragraph;
    const projection = model.revision.paragraphs[source];
    if (saved?.styleId && (projection?.source !== source || projection.style === style)) return saved.styleId;
    if (layout?.paragraph?.styleId && source == null) return layout.paragraph.styleId;
    return styleButtons.find(button => button.dataset.style.toLowerCase() === style)?.dataset.style;
}

export function canStyleBlock({ block }) {
    if (block.attrs.list || !block.isTextblock) return false;
    const source = model.sourceByKey.get(block.attrs.key);
    // Newly inserted text gets its source and eligibility during the preflight save.
    return source == null || model.revision.layout.blocks[source]?.paragraph?.canApplyStyle === true;
}

export function galleryTarget(button) {
    if (!button?.disabled) return button;
    const edit = button.nextElementSibling;
    if (styleGallery.hasAttribute('data-expanded') && edit?.dataset.editStyle && !edit.disabled) return edit;
}

function styleTabStop() {
    return galleryTarget(currentStyle) ?? galleryTarget(styleButtons.find(galleryTarget));
}

export function setStyleTabStop(button) {
    for (const item of styleButtons) {
        item.tabIndex = item === button ? 0 : -1;
        if (nativeStyles.size) {
            const edit = item.nextElementSibling;
            edit.tabIndex = item === button || edit === button ? 0 : -1;
        }
    }
}

function revealCurrentStyle() {
    if (!currentStyle || styleGallery.hasAttribute('data-expanded')) return;
    const clip = styleGallery.getBoundingClientRect();
    const bounds = currentStyle.getBoundingClientRect();
    if (bounds.left < clip.left) styleGallery.scrollLeft += bounds.left - clip.left;
    else if (bounds.right > clip.right) styleGallery.scrollLeft += bounds.right - clip.right;
}

export function collapseStyleGallery(restoreFocus = false) {
    if (!styleGallery.hasAttribute('data-expanded')) return;
    if (styleGallery.hasAttribute('popover')) {
        styleGallery.hidePopover();
        styleGallery.removeAttribute('popover');
    }
    styleGallery.removeAttribute('data-expanded');
    if (nativeStyles.size) for (const button of styleButtons) button.nextElementSibling.hidden = true;
    controls.style.setAttribute('aria-expanded', 'false');
    controls.style.setAttribute('aria-label', 'Expand paragraph styles');
    controls.style.title = 'Expand paragraph styles';
    setStyleTabStop(styleTabStop());
    revealCurrentStyle();
    if (restoreFocus) controls.style.focus({ preventScroll: true });
}

function positionStyleGallery() {
    if (!styleGallery.hasAttribute('data-expanded')) return;
    if (styleGroup.closest('[hidden]')) return collapseStyleGallery();
    const anchor = controls.style.getBoundingClientRect();
    const strip = toolstrip.getBoundingClientRect();
    if (strip.width && (anchor.right <= strip.left || anchor.left >= strip.right)) {
        collapseStyleGallery(styleGallery.contains(document.activeElement));
        return;
    }
    const left = Math.max(styleGroup.getBoundingClientRect().left, strip.left);
    const below = window.innerHeight - anchor.bottom - 13;
    const above = anchor.top - 13;
    const flip = styleGallery.scrollHeight > below && above > below;
    const height = Math.max(0, flip ? above : below);
    styleGallery.style.setProperty('--gallery-height', `${height}px`);
    styleGallery.style.setProperty('--gallery-left', `${Math.max(8, Math.min(left, window.innerWidth - styleGallery.offsetWidth - 8))}px`);
    styleGallery.style.setProperty('--gallery-top', `${flip ? anchor.top - 5 - styleGallery.offsetHeight : anchor.bottom + 5}px`);
}

export function expandStyleGallery() {
    if (controls.style.disabled) return;
    if (!styleGallery.hasAttribute('data-expanded')) {
        styleGallery.setAttribute('data-expanded', '');
        if (nativeStyles.size) for (const button of styleButtons) button.nextElementSibling.hidden = false;
        if (typeof styleGallery.showPopover === 'function') {
            styleGallery.setAttribute('popover', 'manual');
            styleGallery.showPopover();
        }
        controls.style.setAttribute('aria-expanded', 'true');
        controls.style.setAttribute('aria-label', 'Collapse paragraph styles');
        controls.style.title = 'Collapse paragraph styles';
        positionStyleGallery();
    }
    if (styleGallery.hasAttribute('data-expanded')) (styleTabStop() ?? controls.style).focus();
}

function dismissStyleGallery(event) {
    if (!styleGroup.contains(event.target)) collapseStyleGallery();
}

export function updateStyle(blocks, enabled, layoutEnabled) {
    const native = nativeStyles.size > 0;
    if (native) {
        // A protected preview has native focus while the editor retains its last
        // text caret. Carry that preview into the gallery so it cannot style the caret.
        if (!styleGroup.contains(document.activeElement) && !document.activeElement.closest('.editor-command-panel')) {
            const preview = protectedPreview(document.activeElement);
            protectedStyleBlock = preview && view.state.doc.nodeAt(view.posAtDOM(preview, 0));
        }
        if (protectedStyleBlock) blocks = [{ block: protectedStyleBlock }];
    }
    const first = blocks.length ? selectedStyleId(blocks[0].block) : null;
    const id = blocks.every(({ block }) => selectedStyleId(block) === first) ? first : null;
    const writable = native ? editing.canEdit && !drafts.object && objectEditsAvailable() : enabled;
    const applicable = native && layoutEnabled && writable && blocks.every(canStyleBlock);
    // Avoid rewriting every preview and tab stop on each text transaction.
    if (galleryState?.id === id && galleryState?.writable === writable && galleryState?.applicable === applicable) return;
    galleryState = { id, writable, applicable };
    const selected = styleButtons.find(button => button.dataset.style === id);
    controls.style.disabled = !writable;
    controls.style.setAttribute('aria-description', selected || id ? 'Current style: ' + (selected?.textContent ?? id) : 'Mixed styles');
    controls.style.toggleAttribute('data-mixed', !selected);
    if (native) {
        editStyle.disabled = !writable || !nativeStyles.get(id)?.editable;
        editStyle.ariaLabel = editStyle.title = selected ? 'Edit ' + selected.textContent + ' style' : 'Edit style';
    }
    for (const button of styleButtons) {
        const definition = nativeStyles.get(button.dataset.style);
        button.disabled = native ? !applicable || !definition.canApply : !enabled;
        if (native) button.nextElementSibling.disabled = !writable || !definition.editable;
        button.setAttribute('aria-pressed', String(button === selected));
    }
    if (controls.style.disabled) collapseStyleGallery();
    const changed = selected !== currentStyle;
    currentStyle = selected;
    if (changed || !styleGallery.contains(document.activeElement)) setStyleTabStop(styleTabStop());
    if (changed) revealCurrentStyle();
}

export function bindStyleGallery() {
    document.addEventListener('pointerdown', dismissStyleGallery, true);
    document.addEventListener('focusin', dismissStyleGallery);
    toolstrip.addEventListener('scroll', positionStyleGallery, { passive: true });
    window.addEventListener('resize', () => {
        positionStyleGallery();
        revealCurrentStyle();
    });
}
