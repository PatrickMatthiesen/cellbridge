import { drafts, editing, editorIsEditable, objectEditsAvailable } from '../access.js';
import { authoring, byId, controls, editStyle, objects, paragraphDialog, styleFields } from '../controls.js';
import { changeParagraph, editableSelection } from '../document/commands.js';
import { validAlignment } from '../document/schema.js';
import { protectedFormattingTarget } from '../document/selection.js';
import { model } from '../document/sources.js';
import { flushObjectChanges } from '../objects/anchor.js';
import { openObjectPanel, updateObjectControls } from '../objects/controls.js';
import { updateReviewControls } from '../review/controls.js';
import { post } from '../save/api.js';
import { dirty } from '../save/changes.js';
import { recordServerChange } from '../save/history.js';
import { showNotice } from '../save/notice.js';
import { installServerRevision } from '../save/revision.js';
import { session, sync, view } from '../session.js';
import { clearTableCell } from '../tables/selection.js';
import { borderSides, styleInputs, styleValues, updateStyleFields } from './style-fields.js';
import {
    canStyleBlock, collapseStyleGallery, currentStyle, expandStyleGallery, galleryTarget, nativeStyles,
    sameDefinition, selectedStyleId, setStyleTabStop, styleButtons, styleGallery, styleGroup,
} from './style-gallery.js';

export function openStyleEditor(definition) {
    if (!definition?.editable || !editing.canEdit || !objectEditsAvailable() || drafts.object || view.composing ||
        paragraphDialog.open || !sameDefinition(definition)) return;
    collapseStyleGallery();
    const paragraph = definition.paragraph ?? {};
    styleInputs.outlineLevel.disabled = styleInputs.outlineLevel.parentElement.hidden = !definition.canEditOutlineLevel;
    const values = {
        outlineLevel: paragraph.outlineLevel ?? 0,
        font: paragraph.font, size: paragraph.size, bold: paragraph.bold, italic: paragraph.italic,
        color: paragraph.color ?? '#000000', align: validAlignment(definition.align),
        before: paragraph.before, after: paragraph.after, keepNext: paragraph.keepNext, keepLines: paragraph.keepLines,
        pageBreakBefore: paragraph.breakBefore, shaded: Boolean(paragraph.fill), fill: paragraph.fill ?? '#ffffff',
        lineRule: paragraph.exactLineHeight ? 'exact' : paragraph.minimumLineHeight ? 'atLeast'
            : paragraph.lineHeight ? 'multiple' : 'inherit',
        line: paragraph.exactLineHeight ?? paragraph.minimumLineHeight ?? Number((paragraph.lineHeight ?? 1).toFixed(4)),
    };
    for (const side of borderSides) {
        const border = side === 'left' ? paragraph.leftBorder : paragraph.bottom;
        values[side + 'Width'] = border?.width ?? 0;
        values[side + 'Color'] = border?.color ?? values.color;
        values[side + 'Space'] = border?.space ?? 0;
    }
    for (const [field, input] of Object.entries(styleInputs)) {
        if (input.type === 'checkbox') input.checked = Boolean(values[field]);
        else input.value = values[field] ?? '';
    }
    for (const section of styleFields.querySelectorAll('details')) section.open = false;
    drafts.object = { kind: 'style', trigger: editStyle, definition, initial: styleValues() };
    objects.pictureFields.hidden = authoring.tableFields.hidden = authoring.palette.hidden = authoring.uploadFields.hidden = true;
    objects.title.textContent = 'Edit style · ' + definition.name;
    objects.error.textContent = objects.status.textContent = '';
    objects.dialog.setAttribute('aria-describedby', 'word-style-help');
    editStyle.setAttribute('aria-expanded', 'true');
    styleFields.hidden = false;
    byId('word-style-preview').textContent = definition.name;
    updateStyleFields();
    updateReviewControls();
    updateObjectControls();
    editStyle.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
    openObjectPanel(editStyle);
    styleInputs.font.focus();
    styleInputs.font.select();
}

export async function saveStyle(styleEdit) {
    const data = await post(session, { styleEdit });
    recordServerChange(data);
    installServerRevision(data);
    clearTableCell();
}

async function applyStyle(definition) {
    const { state } = view;
    const blocks = editableSelection(state);
    if (!editing.canEdit || !objectEditsAvailable() || drafts.object || view.composing || !definition.canApply ||
        protectedFormattingTarget(state) || !blocks.length || !blocks.every(canStyleBlock)) return;
    const keys = blocks.map(({ block }) => block.attrs.key);
    if (!dirty() && blocks.every(({ block }) => selectedStyleId(block) === definition.id)) return;
    editing.reviewing = true;
    updateReviewControls();
    try {
        await flushObjectChanges();
        // A text save can renumber paragraphs or replace them during reconciliation.
        const sources = keys.map(key => model.sourceByKey.get(key));
        if (dirty() || !objectEditsAvailable() || !sameDefinition(definition) || sources.some(source =>
            !Number.isSafeInteger(source) || !model.revision.layout.blocks[source]?.paragraph?.canApplyStyle)) {
            throw new Error('The paragraphs or style changed. Select the text again and retry.');
        }
        if (sources.every(source => model.revision.layout.blocks[source].paragraph.styleId === definition.id)) return;
        await saveStyle({ kind: 'applyStyle', id: definition.id, sources });
        objects.status.textContent = definition.name + ' style applied.';
    } catch (error) {
        if (dirty() && sync.failure) return;
        if (error.status === 409) {
            sync.failure = { conflict: true };
            showNotice('The document changed on the server. Reopen the document to continue editing.');
        } else showNotice(session.recoveryMessage ? '' : error.message);
    } finally {
        editing.reviewing = false;
        updateReviewControls();
        if (document.activeElement === document.body && editorIsEditable()) view.focus();
    }
}

export function bindStyles() {
    controls.style.addEventListener('click', () => {
        if (styleGallery.hasAttribute('data-expanded')) collapseStyleGallery(true);
        else expandStyleGallery();
    });
    editStyle.addEventListener('click', () => openStyleEditor(nativeStyles.get(currentStyle?.dataset.style)));
    styleGallery.addEventListener('click', event => {
        const button = event.target.closest('button');
        if (!button || button.disabled) return;
        if (button.dataset.editStyle) {
            openStyleEditor(nativeStyles.get(button.dataset.editStyle));
            return;
        }
        collapseStyleGallery();
        view.focus();
        if (nativeStyles.size) void applyStyle(nativeStyles.get(button.dataset.style));
        else changeParagraph('style', button.dataset.style);
    });
    styleGallery.addEventListener('focusin', event => setStyleTabStop(event.target));
    styleGallery.addEventListener('wheel', event => {
        if (styleButtons.length < 2 || controls.style.disabled || event.ctrlKey || event.shiftKey || event.metaKey || event.deltaX || !event.deltaY ||
            styleGallery.hasAttribute('data-expanded')) return;
        const step = Math.sign(event.deltaY);
        const room = step > 0 ? styleGallery.scrollWidth - styleGallery.clientWidth - styleGallery.scrollLeft
            : styleGallery.scrollLeft;
        if (room < 1) return;
        event.preventDefault();
        styleGallery.scrollLeft += step * (styleButtons[1].offsetLeft - styleButtons[0].offsetLeft);
    }, { passive: false });
    styleGroup.addEventListener('keydown', event => {
        if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
        const { key, target } = event;
        const button = target.dataset.editStyle ? target.previousElementSibling : target;
        if (key === 'Escape' && styleGallery.hasAttribute('data-expanded')) {
            collapseStyleGallery(true);
            event.stopPropagation();
        } else if (key === 'ArrowDown' && target === controls.style) {
            expandStyleGallery();
        } else if (key === 'F2' && button.dataset.style && nativeStyles.size) {
            openStyleEditor(nativeStyles.get(button.dataset.style));
        } else if (styleButtons.includes(button) && (['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(key) ||
            ['ArrowDown', 'ArrowUp'].includes(key) && styleGallery.hasAttribute('data-expanded'))) {
            const columns = ['ArrowDown', 'ArrowUp'].includes(key)
                ? styleButtons.filter(item => item.offsetTop === styleButtons[0].offsetTop).length : 1;
            const step = ['ArrowLeft', 'ArrowUp', 'End'].includes(key) ? -columns : columns;
            let next = key === 'Home' ? 0 : key === 'End' ? styleButtons.length - 1 : styleButtons.indexOf(button) + step;
            if (key === 'ArrowDown') next = Math.min(next, styleButtons.length - 1);
            while (styleButtons[next] && !galleryTarget(styleButtons[next])) next += step;
            const item = styleButtons[next];
            if (target.dataset.editStyle && item && !item.nextElementSibling.disabled) item.nextElementSibling.focus();
            else galleryTarget(item)?.focus();
        } else {
            return;
        }
        event.preventDefault();
    });
}
