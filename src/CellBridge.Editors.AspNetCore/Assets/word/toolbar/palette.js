import { drafts, editing, reviewNavigationBusy, writeBlocked } from '../access.js';
import {
    authoring, byId, controls, editStyle, noteEdit, pageDistances, pageOptions, pageSetup, pageStories, references, review,
} from '../controls.js';
import { protectedPreview } from '../document/selection.js';
import { model } from '../document/sources.js';
import { objectCommands, referenceAction } from '../objects/menu.js';
import { noteCommands } from '../objects/notes.js';
import { pageOptionLabels } from '../objects/page-fields.js';
import { openPageSetup } from '../objects/page.js';
import { headings } from '../outline.js';
import { openReviewItem, reviewLists, showReviewLocation } from '../review/cards.js';
import { reviewName } from '../review/labels.js';
import { session, sync, view } from '../session.js';
import { selectedTableCell } from '../tables/selection.js';
import { openParagraphSettings } from './paragraph.js';
import { currentStyle, nativeStyles, styleButtons } from './style-gallery.js';
import { openStyleEditor } from './styles.js';

function wordCommandReason(node) {
    if (!node.disabled) return;
    if (!view) return 'Open a document first.';
    if (node === controls.save && session.saveBlock) return session.saveBlock;
    if (node === review.comment && !editing.canReview) return 'You do not have permission to comment.';
    if (drafts.object) return 'Finish the current edit first.';
    if (editing.reviewing || sync.reconciling || sync.saving && node === controls.save) return 'Wait for the document to finish updating.';
    if (writeBlocked()) return 'Resolve the save problem first.';
    if (node === review.mode || node === review.comment) {
        return editing.mode === 'viewing' && editing.canReview ? 'Switch to Editing or Suggesting.' :
            drafts.review ? 'Finish the current review first.' : 'This document is read-only.';
    }
    if (!editing.allowEditing) return model.revision.trackChanges ? 'Track Changes is on.' : 'This document is read-only.';
    if (editing.mode !== 'editing') return 'Switch to Editing mode.';
    if (node === controls.save) return 'No unsaved changes.';
    if (node === controls.undo || node === controls.redo) return node === controls.undo ? 'Nothing to undo.' : 'Nothing to redo.';
    if (node === authoring.layout) return 'Select an editable table cell.';
    if (node === editStyle) return currentStyle ? 'This style cannot be edited.' : 'Select one style to edit.';
    if (nativeStyles.has(node.dataset.style)) return nativeStyles.get(node.dataset.style).canApply
        ? 'Select editable body paragraphs outside lists and fields.' : 'This style cannot be applied.';
    if (node === references.button || node === references.options) return 'Contents editing is unavailable for this document.';
    if (node === noteEdit.button) return 'Place the caret in an editable body paragraph that supports notes.';
    if (node === pageSetup.button) return 'Page setup is unavailable for this document.';
    if (node === controls.link) return 'Choose an editable paragraph without footnotes or endnotes.';
    if (controls.spacing.disabled && controls.tools.contains(node)) return 'Choose editable paragraph text.';
    if (node === controls.pageBreak || node === controls.increaseIndent || node === controls.decreaseIndent) {
        return 'The paragraph layout is locked.';
    }
}

function wordNavigation(items, origin) {
    if (drafts.object || drafts.review || editing.reviewing || sync.reconciling || view.composing) return;
    const page = byId('browser-page');
    if (!page.disabled && page.getClientRects().length) items.push({
        id: 'word-browser-page', label: 'Go to page', aliases: 'jump page number', icon: 'page', navigate: true,
        run() { page.focus(); page.select(); },
    });
    for (const [index, heading] of headings.entries()) {
        items.push({
            id: 'word-heading-' + heading.key, label: heading.button.textContent, icon: 'heading', navigate: true,
            description: `Heading ${heading.item.dataset.level} · Paragraph ${heading.index + 1}`,
            aliases: `outline section ${index + 1} go to heading`, run: () => heading.button.click(),
        });
    }
    for (const [index, note] of view.dom.querySelectorAll('.word-footnote').entries()) {
        const label = note.getAttribute('aria-label');
        items.push({
            id: 'word-footnote-' + index, label, description: note.textContent, icon: 'note', navigate: true,
            run() {
                if (!view.dom.contains(note)) return;
                (note.hasAttribute('data-word-note') ? note : protectedPreview(note))?.focus({ preventScroll: true });
                note.scrollIntoView({ block: 'center' });
            },
        });
    }
    if (!references.button.disabled) {
        for (const anchor of view.dom.querySelectorAll('[data-word-reference]')) {
            if (anchor.contains(origin)) continue;
            const node = view.state.doc.nodeAt(view.posAtDOM(anchor, 0, -1));
            const command = referenceAction(node, anchor);
            items.push({ ...command, id: command.id + '-' + node.attrs.key, navigate: true,
                description: anchor.textContent, run() {
                    if (!view.dom.contains(anchor)) return;
                    anchor.scrollIntoView({ block: 'center' });
                    command.run();
                } });
        }
    }
    if (reviewNavigationBusy()) return;
    for (const item of [...reviewLists.all, ...reviewLists.changes]) {
        items.push({
            id: 'word-review-' + (item.kind ?? 'comment') + '-' + item.id,
            label: reviewName(item) + (item.text ? ' · ' + item.text : ''), description: item.author,
            aliases: item.kind ? 'review tracked changes revisions' : 'review notes thread', icon: 'note', navigate: true,
            run() {
                if (reviewNavigationBusy() || !model.reviewsBySource.get(item.source)?.includes(item)) return;
                openReviewItem(item);
                showReviewLocation(item);
            },
        });
    }
}

export function bindCommandPalette() {
    document.addEventListener('editorcommands', ({ detail }) => {
        const { items, suggested, origin } = detail;
        detail.reason = wordCommandReason;
        if (!view) return;
        wordNavigation(items, origin);
        for (const command of noteCommands()) {
            items.push({ ...command, icon: 'note', aliases: 'add reference',
                disabled: noteEdit.button.disabled, reason: wordCommandReason(noteEdit.button) });
        }
        for (const [index, button] of styleButtons.entries()) {
            const definition = nativeStyles.get(button.dataset.style);
            if (button === currentStyle || !definition?.editable) continue;
            items.push({
                id: 'word-style-edit-' + index, label: 'Edit ' + definition.name + ' style', aliases: 'modify paragraph style',
                icon: 'edit', submenu: true, navigate: true, disabled: controls.style.disabled,
                reason: wordCommandReason(controls.style), run: () => openStyleEditor(definition),
            });
        }
        const outlineReason = !headings.length ? 'Add a heading to show the outline.' :
            document.body.classList.contains('focused') ? 'Exit focus mode to show the outline.' : undefined;
        items.push({
            id: 'word-outline', label: 'Toggle document outline', aliases: 'headings sidebar navigation pane',
            disabled: Boolean(outlineReason), reason: outlineReason,
            icon: 'heading', run: () => { controls.outline.open = !controls.outline.open; },
        }, {
            id: 'word-paragraph-settings', label: 'Paragraph settings', aliases: 'indentation line spacing page break before',
            icon: 'edit', submenu: true, disabled: controls.spacing.disabled || Boolean(drafts.object),
            reason: wordCommandReason(controls.spacing), run: openParagraphSettings,
        });
        for (const [field, input] of Object.entries(pageOptions)) {
            if (field === 'columnGap') continue;
            const available = model.revision.layout?.page?.[field] != null;
            const kind = field.replace(/Text$/, '');
            const label = field in pageStories ? 'Edit ' + kind : pageOptionLabels[field];
            items.push({
                id: 'word-edit-' + kind, label, aliases: 'page setup insert change ' +
                    (field === 'columns' ? 'layout one two three column spacing gap'
                        : field in pageDistances ? 'distance position' : field === 'footerPageNumbering' ? 'numbering total' : 'text'),
                icon: 'page', submenu: true,
                disabled: pageSetup.button.disabled || !available,
                reason: wordCommandReason(pageSetup.button) ?? (available ? undefined : 'This setting cannot be edited here.'),
                run: () => openPageSetup(pageSetup.button, input),
            });
        }

        const reference = origin?.closest('[data-word-reference]');
        if (reference && !references.button.disabled) {
            const node = view.state.doc.nodeAt(view.posAtDOM(reference, 0, -1));
            const command = referenceAction(node, reference);
            items.push(command);
            suggested.push(command.id, references.button, references.options, controls.findToggle);
            return;
        }
        const target = origin?.closest('[data-object-edit]') ?? selectedTableCell?.cell;
        const preview = protectedPreview(target);
        if (preview && editing.canEdit && !writeBlocked() && !drafts.object && !target.closest('[inert]')) {
            const node = view.state.doc.nodeAt(view.posAtDOM(preview, 0, -1));
            const context = objectCommands(node, target, true);
            if (context) {
                const picture = target.dataset.objectEdit === 'picture';
                for (const item of context.items) {
                    if (item) items.push({ ...item, icon: picture ? 'edit' : 'table' });
                }
                if (picture) suggested.push('word-picture-properties', 'word-replace-picture', authoring.insertPicture, controls.findToggle);
                else suggested.push('word-edit-cell', authoring.layout, 'word-table-rowAfter', 'word-table-columnAfter',
                    'word-paragraph-below-table');
                return;
            }
        }
        if (!editing.canEdit || protectedPreview(origin)) suggested.push(controls.findToggle, 'word-outline', review.toggle, 'print', 'download-copy');
        else if (!view.state.selection.empty) suggested.push(controls.link, review.comment, controls.highlight, controls.clear, controls.findToggle);
        else suggested.push('style-heading1', authoring.insertTable, authoring.insertPicture, controls.pageBreak, review.comment);
    });
}
