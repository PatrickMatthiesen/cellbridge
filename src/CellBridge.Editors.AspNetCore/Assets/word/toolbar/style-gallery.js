import { drafts, editing, objectEditsAvailable } from '../access.js';
import { byId, controls, editStyle, toolstrip } from '../controls.js';
import { protectedPreview } from '../document/selection.js';
import { model } from '../document/sources.js';
import { view } from '../session.js';
import { stylePreview } from './style-fields.js';

export function sameDefinition(definition) {
    return JSON.stringify(nativeStyles.get(definition.id)) === JSON.stringify(definition);
}

export const styleGallery = byId('word-style-gallery');
const styleStrip = styleGallery.parentElement;
export const styleGroup = styleStrip.parentElement;
const basicStyles = [...styleGallery.children];
for (const button of basicStyles) {
    button.title = 'Apply ' + button.textContent + ' style';
}
export let styleButtons = basicStyles;
export let nativeStyles = new Map();
export let currentStyle = styleButtons[0];
let galleryState;
export let protectedStyleBlock;

export function renderStyleGallery(styles, useBasicStyles = true) {
    // Some packages reserve even the built-in names for other document parts.
    const count = styles.length || (useBasicStyles ? basicStyles.length : 0);
    if (count === styleButtons.length && styles.length === nativeStyles.size &&
        styles.every((style, index) => style.id === styleButtons[index].dataset.style && sameDefinition(style))) return;
    collapseStyleGallery();
    nativeStyles = new Map(styles.map(style => [style.id, style]));
    styleGroup.hidden = count === 0;
    styleStrip.style.setProperty('--style-total', count);
    styleGallery.toggleAttribute('data-native', !!styles.length);
    editStyle.hidden = !styles.length;
    galleryState = null;
    currentStyle = null;
    if (!styles.length) {
        styleButtons = useBasicStyles ? basicStyles : [];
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
        if (style.editable) button.setAttribute('aria-keyshortcuts', 'F2');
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
        if (style.editable) edit.setAttribute('aria-keyshortcuts', 'F2');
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
    // A plain paragraph in a file without a default projects as "normal", but
    // it has no native style yet. Keep the Normal command actionable.
    if (saved && (projection?.source !== source || projection.style === style)) return saved.styleId ?? undefined;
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
        const edit = item.nextElementSibling;
        const active = item === button || (nativeStyles.size && edit === button);
        item.tabIndex = active && !item.disabled ? 0 : -1;
        if (nativeStyles.size) edit.tabIndex = active && !edit.disabled && !edit.hidden ? 0 : -1;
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
    const strip = toolstrip.getBoundingClientRect();
    const trigger = controls.style.getBoundingClientRect();
    if (strip.width && (trigger.right <= strip.left || trigger.left >= strip.right)) {
        collapseStyleGallery(styleGallery.contains(document.activeElement));
        return;
    }
    const anchor = styleStrip.getBoundingClientRect();
    const viewport = window.visualViewport;
    const gutter = 8;
    const leftEdge = (viewport?.offsetLeft ?? 0) + gutter;
    const topEdge = (viewport?.offsetTop ?? 0) + gutter;
    const rightEdge = leftEdge + (viewport?.width ?? window.innerWidth) - 2 * gutter;
    const bottomEdge = topEdge + (viewport?.height ?? window.innerHeight) - 2 * gutter;
    // Expand toward the start of the strip, keeping the arrow in place. Each
    // native preview also needs space for its Edit button.
    const right = Math.min(rightEdge, anchor.right);
    const room = right - leftEdge;
    const preferred = styleButtons.length === 1 ? anchor.width
        : Math.min(styleButtons.length, 6) * (nativeStyles.size ? 168 : 122) + 4;
    const width = Math.max(0, Math.min(preferred, room >= 200 ? room : rightEdge - leftEdge));
    const left = Math.max(leftEdge, right - width);
    const overlapsTrigger = left < trigger.right && left + width > trigger.left;
    const top = Math.max(topEdge, overlapsTrigger ? anchor.bottom + 4 : anchor.top);
    const bottom = Math.min(bottomEdge, overlapsTrigger ? anchor.top - 4 : anchor.bottom);
    styleGallery.style.setProperty('--gallery-width', `${width}px`);
    const below = bottomEdge - top;
    const above = bottom - topEdge;
    const flip = styleGallery.scrollHeight + 2 > below && above > below;
    styleGallery.style.setProperty('--gallery-height', `${Math.max(0, flip ? above : below)}px`);
    styleGallery.style.setProperty('--gallery-left', `${left}px`);
    styleGallery.style.setProperty('--gallery-top', `${flip ? bottom - styleGallery.offsetHeight : top}px`);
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
    controls.style.disabled = !writable || !styleButtons.length;
    controls.style.setAttribute('aria-description', id === null ? 'Mixed styles'
        : id === undefined ? 'No paragraph style' : 'Current style: ' + (selected?.textContent ?? id));
    controls.style.toggleAttribute('data-mixed', id === null);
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
    window.visualViewport?.addEventListener('resize', positionStyleGallery);
    window.visualViewport?.addEventListener('scroll', positionStyleGallery);
    window.addEventListener('resize', () => {
        positionStyleGallery();
        revealCurrentStyle();
    });
}
