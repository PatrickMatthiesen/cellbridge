import { notesField, previews, rail, thumbnails } from './dom.js';
import { canOpenSlidePanel, canRenameSection, mayMoveSlide } from './guards.js';
import { historySlide } from './identity.js';
import { recoveryCommand } from './recovery.js';
import { session } from './session.js';
import { drafts, interaction, model, saveState } from './state.js';
import { showError, updateDraftWarning } from './status.js';

export function thumbnailButton(number) {
    return drafts.section?.number === number ? drafts.section.button : rail.children[number];
}

export function createThumbnailRail({ renderer, runEdit, selectSlide }) {
    const thumbnailObserver = typeof IntersectionObserver === 'function'
        ? new IntersectionObserver(observeThumbnailVisibility, { root: rail }) : null;
    let pageAway = false;
    let thumbnailDrop;

    function addThumbnail(slide, number) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'thumbnail';
        const label = document.createElement('span');
        label.className = 'thumbnail-number';
        const prefix = document.createElement('span');
        prefix.className = 'thumbnail-number-prefix';
        prefix.textContent = 'Slide ';
        const numberText = document.createTextNode(`${number + 1} `);
        label.append(prefix, numberText);
        const preview = document.createElement('span');
        preview.className = 'slide';
        preview.setAttribute('aria-hidden', 'true');
        button.append(label, preview);
        updateThumbnailSection(button, slide);
        const thumbnail = { slide, number, numberText, preview, visible: undefined, rendered: false };
        button.addEventListener('click', () => {
            const current = thumbnails.get(button);
            if (current && (!saveState.authoring || drafts.cell?.leaving)) selectSlide(current.number);
        });
        rail.insertBefore(button, rail.children[number] ?? null);
        thumbnails.set(button, thumbnail);
        if (!thumbnailObserver) updateThumbnail(button);
        else if (!pageAway) thumbnailObserver.observe(button);
    }

    function updateThumbnailSection(button, slide) {
        const name = slide.sectionName || (slide.canRenameSection === true ? 'Unnamed section' : '');
        let label = button.querySelector('.thumbnail-section');
        if (!name) {
            label?.remove();
            return;
        }
        if (!label) {
            label = document.createElement('span');
            label.className = 'thumbnail-section';
            button.append(label);
        }
        if (label.textContent !== name) label.textContent = name;
    }

    function renameSection(button) {
        const thumbnail = thumbnails.get(button);
        if (!thumbnail || drafts.section || interaction.composingField || notesField.compositionSlide != null ||
            !canRenameSection(thumbnail.slide) || !canOpenSlidePanel()) return;
        const { number, slide } = thumbnail;
        if (historySlide(model.deck.slides, slide.slideId) !== number) return;
        if (number !== model.index) selectSlide(number);
        revealThumbnail();
        // Keep the text field outside the draggable button and in the same slot in the rail.
        const row = document.createElement('div');
        row.className = 'section-editor';
        const field = document.createElement('input');
        field.id = 'section-name';
        field.setAttribute('aria-label', 'Section name');
        field.maxLength = 256;
        field.value = slide.sectionName ?? '';
        field.autocomplete = 'off';
        const draft = drafts.section = { field, initial: field.value, button, slide, number };
        button.replaceWith(row);
        row.append(button, field);
        field.addEventListener('input', updateDraftWarning);
        field.addEventListener('keydown', event => {
            if (event.isComposing || event.keyCode === 229 || !['Enter', 'Escape'].includes(event.key)) return;
            event.preventDefault();
            finish(event.key === 'Enter', true);
        });
        field.addEventListener('blur', event => finish(true, !event.relatedTarget));
        field.focus();
        field.select();

        function finish(commit, restoreFocus) {
            if (drafts.section !== draft) return;
            const text = field.value;
            drafts.section = undefined;
            row.replaceWith(button);
            updateDraftWarning();
            if (restoreFocus) button.focus({ preventScroll: true });
            if (!commit || text === draft.initial || !text.trim()) return;
            const edit = { kind: 'renameSection', slide: number, slideId: slide.slideId, text };
            if (model.deck.slides[number] !== slide || !canRenameSection(slide) || (slide.sectionName ?? '') !== draft.initial) {
                saveState.recoveryAuthoring = recoveryCommand(edit, { ...slide, sectionName: draft.initial });
                session.setRecoveryNeeded(true);
                showError('The section changed while you were editing. Copy your proposed name before reloading.', false);
                return;
            }
            void runEdit(edit);
        }
    }

    function updateThumbnail(button) {
        const thumbnail = thumbnails.get(button);
        if (!thumbnail) return;
        const { slide, preview, visible, rendered } = thumbnail;
        const show = !thumbnailObserver || visible || button.hasAttribute('aria-current');
        if (show === rendered) return;

        if (show) renderer.render(preview, slide, true);
        else clearThumbnailPreview(thumbnail);
        thumbnail.rendered = show;
    }

    function clearThumbnailPreview({ slide, preview }) {
        preview.replaceChildren();
        preview.style.backgroundColor = '';
        preview.style.backgroundImage = '';
        for (const shape of slide.shapes) {
            for (const paragraph of shape.paragraphs) previews.delete(paragraph);
        }
    }

    function replaceThumbnailSlide(button, slide, number) {
        const thumbnail = thumbnails.get(button);
        const { slide: previous } = thumbnail;
        if (previous.shapes !== slide.shapes && thumbnail.rendered) {
            clearThumbnailPreview(thumbnail);
            renderer.render(thumbnail.preview, slide, true);
        }
        thumbnail.slide = slide;
        if (thumbnail.number !== number) {
            thumbnail.numberText.nodeValue = `${number + 1} `;
            thumbnail.number = number;
        }
        if (previous.sectionName !== slide.sectionName || previous.canRenameSection !== slide.canRenameSection)
            updateThumbnailSection(button, slide);
    }

    function removeThumbnail(button) {
        thumbnailObserver?.unobserve(button);
        const thumbnail = thumbnails.get(button);
        if (thumbnail.rendered) clearThumbnailPreview(thumbnail);
        thumbnails.delete(button);
        button.remove();
    }

    function observeThumbnailVisibility(entries) {
        if (pageAway) return;
        for (const { target, isIntersecting } of entries) {
            const thumbnail = thumbnails.get(target);
            if (!thumbnail) continue;
            thumbnail.visible = isIntersecting;
            updateThumbnail(target);
        }
    }

    function clearThumbnails() {
        clearThumbnailDrag();
        thumbnailObserver?.disconnect();
        thumbnails.clear();
        rail.replaceChildren();
    }

    function revealThumbnail() {
        const selected = thumbnailButton(model.index);
        if (pageAway || model.presenting || !selected || !rail.clientWidth || !rail.clientHeight) return;
        const railBounds = rail.getBoundingClientRect();
        const bounds = selected.getBoundingClientRect();
        const left = railBounds.left + rail.clientLeft;
        const top = railBounds.top + rail.clientTop;
        const dx = bounds.left < left ? bounds.left - left : Math.max(0, bounds.right - left - rail.clientWidth);
        const dy = bounds.top < top ? bounds.top - top : Math.max(0, bounds.bottom - top - rail.clientHeight);
        if (dx) rail.scrollLeft += dx;
        if (dy) rail.scrollTop += dy;
    }

    function moveSlide(source, target) {
        if (!mayMoveSlide() || source < 0 || target < 0 || target >= model.deck.slides.length || source === target) return;
        void runEdit({ kind: 'slideMove', slide: source, target });
    }

    function clearThumbnailDrop() {
        thumbnailDrop?.removeAttribute('data-drop');
        thumbnailDrop = undefined;
    }

    function clearThumbnailDrag() {
        clearThumbnailDrop();
        interaction.thumbnailDrag?.removeAttribute('data-dragging');
        interaction.thumbnailDrag = undefined;
    }

    function thumbnailDestination(event, button) {
        const bounds = button.getBoundingClientRect();
        const horizontal = getComputedStyle(rail).display === 'flex';
        const after = horizontal ? event.clientX > bounds.left + bounds.width / 2 :
            event.clientY > bounds.top + bounds.height / 2;
        const source = [...rail.children].indexOf(interaction.thumbnailDrag);
        const gap = [...rail.children].indexOf(button) + Number(after);
        return { source, target: gap > source ? gap - 1 : gap, after };
    }

    if (typeof ResizeObserver === 'function') new ResizeObserver(revealThumbnail).observe(rail);

    window.addEventListener('pagehide', () => {
        pageAway = true;
        thumbnailObserver?.disconnect();
        thumbnailObserver?.takeRecords();
    });
    window.addEventListener('pageshow', () => {
        if (!pageAway) return;
        pageAway = false;
        if (!thumbnailObserver) return;
        for (const button of thumbnails.keys()) thumbnailObserver.observe(button);
    });

    rail.addEventListener('dragstart', event => {
        const button = event.target.closest('.thumbnail');
        if (!button?.draggable || !mayMoveSlide()) {
            event.preventDefault();
            return;
        }
        interaction.thumbnailDrag = button;
        interaction.thumbnailDrag.dataset.dragging = '';
        event.dataTransfer.effectAllowed = 'move';
        event.dataTransfer.setData('text/plain', button.querySelector('.thumbnail-number').textContent.trim());
    });
    rail.addEventListener('dragover', event => {
        const button = event.target.closest('.thumbnail');
        clearThumbnailDrop();
        if (!interaction.thumbnailDrag || !button || !mayMoveSlide()) return;
        const { source, target, after } = thumbnailDestination(event, button);
        if (source === target) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = 'move';
        thumbnailDrop = button;
        button.dataset.drop = after ? 'after' : 'before';
    });
    rail.addEventListener('dragleave', event => {
        if (!rail.contains(event.relatedTarget)) clearThumbnailDrop();
    });
    rail.addEventListener('drop', event => {
        const button = event.target.closest('.thumbnail');
        if (!interaction.thumbnailDrag || !button || !mayMoveSlide()) return;
        event.preventDefault();
        const { source, target } = thumbnailDestination(event, button);
        clearThumbnailDrag();
        moveSlide(source, target);
    });
    rail.addEventListener('dragend', clearThumbnailDrag);

    return {
        addThumbnail, removeThumbnail, updateThumbnailSection, renameSection, updateThumbnail, replaceThumbnailSlide,
        clearThumbnails, revealThumbnail, moveSlide, clearThumbnailDrag,
    };
}
