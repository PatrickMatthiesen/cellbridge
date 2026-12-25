import { closeHistory, TextSelection } from '../../word-engine.js';
import { editing, writeBlocked } from '../access.js';
import { byId, controls, linkDialog } from '../controls.js';
import { activeValue, applyTextFormatting, editableSelection, mixedValue } from '../document/commands.js';
import { validLink } from '../document/format.js';
import { schema } from '../document/schema.js';
import { protectedFormattingTarget } from '../document/selection.js';
import { updateHistoryButtons } from '../save/history.js';
import { showNotice } from '../save/notice.js';
import { view } from '../session.js';

let linkTarget;

function updateLinkShortcut() {
    const shortcut = window.CellBridgeCommands?.linkShortcut;
    if (!shortcut) return;
    controls.link.title = `Insert or edit hyperlink (${shortcut.label})`;
    controls.link.setAttribute('aria-keyshortcuts', shortcut.aria);
    byId('word-link-shortcut').textContent = shortcut.label;
}

function linkRange(state) {
    const { from, to, $cursor } = state.selection;
    const type = schema.marks.link;
    if (!$cursor) return { from, to, value: activeValue(state, type) };

    // A single link may span several Word runs with different formatting.
    const { parent, parentOffset } = $cursor;
    let { node, index, offset } = parent.childAfter(parentOffset);
    if (!node || !type.isInSet(node.marks)) {
        ({ node, index, offset } = parent.childBefore(parentOffset));
    }
    const mark = node && type.isInSet(node.marks);
    if (!mark) return { from, to, value: null };
    let start = $cursor.start() + offset;
    let end = start + node.nodeSize;
    for (let i = index - 1; i >= 0 && mark.isInSet(parent.child(i).marks); i--) start -= parent.child(i).nodeSize;
    for (let i = index + 1; i < parent.childCount && mark.isInSet(parent.child(i).marks); i++) end += parent.child(i).nodeSize;
    return { from: start, to: end, value: mark.attrs.value };
}

export function currentLinkTarget(state) {
    return state.doc === linkTarget?.doc && state.selection.eq(linkTarget.selection);
}

export function openLink(anchor) {
    const { state } = view;
    if (!editing.canEdit || writeBlocked() || view.composing || protectedFormattingTarget(state)) return;
    const blocks = editableSelection(state);
    if (!blocks.length) return;
    if (blocks.some(({ block }) => block.attrs.notes?.length)) {
        showNotice('To add a link, select a paragraph without footnotes or endnotes.');
        return;
    }
    const { from, to, value } = linkRange(state);
    const inline = state.selection.$from.parent.isTextblock && state.selection.$from.sameParent(state.selection.$to);
    const text = inline ? state.doc.textBetween(from, to) : '';
    linkTarget = { doc: state.doc, selection: state.selection, from, to, value, text };
    byId('link-title').textContent = value ? 'Edit link' : 'Insert link';
    linkText.parentElement.hidden = !inline || /[\r\n]/.test(text);
    linkText.value = text;
    linkUrl.value = value === mixedValue ? '' : value ?? '';
    linkError.textContent = '';
    byId('link-remove').hidden = !value;
    linkOpen.hidden = !validLink(value);
    if (!linkOpen.hidden) linkOpen.href = value;
    controls.link.setAttribute('aria-expanded', 'true');
    window.CellBridgePanel.open(linkDialog, anchor, { modal: true });
    updateHistoryButtons();
    linkUrl.focus();
    linkUrl.select();
}

export function closeLink(focus = true) {
    linkDialog.close();
    linkTarget = null;
    linkOpen.removeAttribute('href');
    controls.link.setAttribute('aria-expanded', 'false');
    updateHistoryButtons();
    if (focus) view.focus();
}

function applyLink(remove) {
    const { state } = view;
    if (!linkDialog.open || !currentLinkTarget(state) || !editing.canEdit || writeBlocked() ||
        view.composing || protectedFormattingTarget(state)) return;
    const { from, to, value, text } = linkTarget;
    const link = remove ? null : linkUrl.value.trim();
    if (!remove && !validLink(link)) {
        linkError.textContent = link.length > 4096 ? 'Use a web address of up to 4,096 characters.'
            : 'Enter a full http:// or https:// web address without sign-in details.';
        linkUrl.focus();
        return;
    }
    const tr = state.tr;
    const label = linkText.parentElement.hidden ? text : linkText.value || link;
    if (!remove && label !== text) {
        const marks = from === to ? state.storedMarks ?? state.selection.$from.marks() : state.doc.resolve(from).nodeAfter.marks;
        const linked = schema.marks.link.create({ value: link }).addToSet(marks);
        tr.replaceWith(from, to, schema.text(label, linked));
        tr.setSelection(TextSelection.create(tr.doc, from + label.length));
    } else if (link !== value) {
        applyTextFormatting(tr, { link }, from, to);
    }
    closeLink(false);
    if (tr.docChanged) view.dispatch(closeHistory(tr).scrollIntoView());
    view.focus();
}

export function bindLinks() {
    document.addEventListener('editorcommandschemechange', updateLinkShortcut);
    updateLinkShortcut();
    controls.link.addEventListener('click', () => openLink(controls.link));
    byId('link-form').addEventListener('submit', event => {
        event.preventDefault();
        applyLink(false);
    });
    linkUrl.addEventListener('input', () => {
        linkError.textContent = '';
        linkOpen.hidden = linkUrl.value !== linkTarget?.value;
    });
    byId('link-remove').addEventListener('click', () => applyLink(true));
    byId('link-cancel').addEventListener('click', () => closeLink());
    linkDialog.addEventListener('cancel', event => {
        event.preventDefault();
        closeLink(!window.CellBridgePanel.redirected(linkDialog));
    });
}

const linkUrl = byId('link-url');
const linkText = byId('link-text');
const linkOpen = byId('link-open');
const linkError = byId('link-error');
