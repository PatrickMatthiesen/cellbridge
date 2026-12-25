import { drafts, editing, objectEditsAvailable, writeBlocked } from '../access.js';
import {
    authoring, byId, controls, editStyle, noteEdit, pageOptions, pageSetup, references, review,
} from '../controls.js';
import { changeParagraph, clearFormatting, listCommand, markCommand, toggleScript } from '../document/commands.js';
import { openFind } from '../document/search.js';
import { model } from '../document/sources.js';
import { noteCommands } from '../objects/notes.js';
import { openAuthoring } from '../objects/insert.js';
import { openPageSetup } from '../objects/page.js';
import { headings } from '../outline.js';
import { addComment } from '../review/comments.js';
import { showPanel } from '../review/panel.js';
import { applyHistory } from '../save/undo.js';
import { view } from '../session.js';
import { openParagraphSettings } from './paragraph.js';
import { currentStyle, nativeStyles, styleButtons } from './style-gallery.js';
import { openStyleEditor } from './styles.js';

function clickIfEnabled(node) {
    if (node && !node.disabled) node.click();
}

function setMode(mode) {
    if (review.mode.disabled || review.mode.value === mode) return;
    review.mode.value = mode;
    review.mode.dispatchEvent(new Event('change', { bubbles: true }));
}

function setZoom(value) {
    const zoom = byId('zoom');
    if (!zoom || zoom.disabled) return;
    zoom.value = value;
    zoom.dispatchEvent(new Event('change', { bubbles: true }));
}

function alignOption(align, label) {
    const button = controls.alignments.find(node => node.dataset.align === align);
    return {
        id: 'word-align-' + align,
        label,
        checked: button?.getAttribute('aria-pressed') === 'true',
        disabled: !button || button.disabled,
        run: () => clickIfEnabled(button),
    };
}

function markOption(mark, label, shortcut) {
    const button = controls.marks.find(node => node.dataset.mark === mark);
    return {
        id: 'word-mark-' + mark,
        label,
        shortcut,
        checked: button?.getAttribute('aria-pressed') === 'true',
        disabled: !button || button.disabled,
        run: () => {
            if (!button || button.disabled) return;
            button.click();
        },
    };
}

function scriptOption(id, label) {
    const button = byId(id);
    return {
        id: 'word-script-' + id,
        label,
        checked: button?.getAttribute('aria-pressed') === 'true',
        disabled: !button || button.disabled,
        run: () => {
            if (!button || button.disabled) return;
            toggleScript(id);
            view?.focus();
        },
    };
}

function columnItems() {
    const columnsInput = pageOptions.columns;
    const current = model.revision?.layout?.page?.columns;
    const disabled = pageSetup.button.disabled || current == null;
    return [1, 2, 3].map(count => ({
        id: 'word-columns-' + count,
        label: count === 1 ? 'One column' : count === 2 ? 'Two columns' : 'Three columns',
        checked: current === count,
        disabled,
        opensPanel: true,
        run: () => openPageSetup(pageSetup.button, columnsInput, count),
    }));
}

export function bindWordMenubar() {
    const menubar = window.CellBridgeMenubar;
    if (!menubar) return;

    menubar.register([
        {
            id: 'file',
            label: 'File',
            items: () => {
                const save = byId('save');
                const download = byId('download-copy');
                const versions = byId('version-history');
                const print = byId('print');
                return [
                    {
                        id: 'menu-word-save',
                        label: 'Save',
                        shortcut: 'Control+s Meta+s',
                        disabled: !save || save.disabled,
                        run: () => clickIfEnabled(save),
                    },
                    null,
                    {
                        id: 'menu-word-download',
                        label: 'Download a copy (.docx)',
                        aliases: 'export save as docx',
                        disabled: !download || download.disabled || download.hasAttribute('aria-busy'),
                        run: () => clickIfEnabled(download),
                    },
                    {
                        id: 'menu-word-versions',
                        label: 'Version history',
                        aliases: 'revisions restore previous versions',
                        opensPanel: true,
                        disabled: !versions || versions.disabled,
                        run: () => clickIfEnabled(versions),
                    },
                    null,
                    {
                        id: 'menu-word-page-setup',
                        label: 'Page setup…',
                        aliases: 'margins orientation paper size columns header footer',
                        opensPanel: true,
                        disabled: pageSetup.button.disabled,
                        run: () => openPageSetup(),
                    },
                    {
                        id: 'menu-word-print',
                        label: 'Print',
                        shortcut: 'Control+p Meta+p',
                        disabled: !print || print.disabled,
                        run: () => clickIfEnabled(print),
                    },
                ];
            },
        },
        {
            id: 'edit',
            label: 'Edit',
            items: () => [
                {
                    id: 'menu-word-undo',
                    label: 'Undo',
                    shortcut: 'Control+z Meta+z',
                    disabled: controls.undo.disabled,
                    run: () => { applyHistory(true); view?.focus(); },
                },
                {
                    id: 'menu-word-redo',
                    label: 'Redo',
                    shortcut: 'Control+Shift+z Meta+Shift+z',
                    disabled: controls.redo.disabled,
                    run: () => { applyHistory(false); view?.focus(); },
                },
                null,
                {
                    id: 'menu-word-find',
                    label: 'Find and replace…',
                    shortcut: 'Control+f Meta+f',
                    disabled: controls.findToggle.disabled,
                    run: () => openFind(false),
                },
            ],
        },
        {
            id: 'view',
            label: 'View',
            items: () => {
                const zoom = byId('zoom');
                const focusButton = byId('focus-mode');
                const focused = document.body.classList.contains('focused');
                return [
                    {
                        label: 'Mode',
                        submenu: () => [
                            { id: 'word-mode-editing', label: 'Editing', checked: editing.mode === 'editing',
                                disabled: review.mode.disabled || !editing.allowEditing, run: () => setMode('editing') },
                            { id: 'word-mode-suggesting', label: 'Suggesting', checked: editing.mode === 'suggesting',
                                disabled: review.mode.disabled || !editing.canReview, run: () => setMode('suggesting') },
                            { id: 'word-mode-viewing', label: 'Viewing', checked: editing.mode === 'viewing',
                                disabled: review.mode.disabled, run: () => setMode('viewing') },
                        ],
                    },
                    null,
                    {
                        id: 'menu-word-outline',
                        label: 'Document outline',
                        checked: Boolean(controls.outline.open && headings.length > 0 && !focused),
                        disabled: !headings.length || focused,
                        run: () => { controls.outline.open = !controls.outline.open; },
                    },
                    {
                        id: 'menu-word-focus',
                        label: focused ? 'Exit focus mode' : 'Focus mode',
                        checked: focused,
                        disabled: !focusButton || focusButton.disabled,
                        run: () => clickIfEnabled(focusButton),
                    },
                    null,
                    {
                        label: 'Zoom',
                        submenu: () => [...(zoom?.options ?? [])].map(option => ({
                            id: 'word-zoom-' + option.value,
                            label: option.label,
                            checked: zoom.value === option.value,
                            disabled: zoom.disabled,
                            run: () => setZoom(option.value),
                        })),
                    },
                ];
            },
        },
        {
            id: 'insert',
            label: 'Insert',
            items: () => {
                const notes = noteCommands();
                const footnote = notes.find(item => /footnote/i.test(item.label));
                const endnote = notes.find(item => /endnote/i.test(item.label));
                return [
                    {
                        id: 'menu-word-picture',
                        label: 'Picture…',
                        disabled: authoring.insertPicture.disabled,
                        run: () => clickIfEnabled(authoring.insertPicture),
                    },
                    {
                        id: 'menu-word-table',
                        label: 'Table',
                        disabled: authoring.insertTable.disabled,
                        run: () => clickIfEnabled(authoring.insertTable),
                    },
                    {
                        id: 'menu-word-custom-table',
                        label: 'Custom table size…',
                        opensPanel: true,
                        disabled: authoring.insertTable.disabled,
                        run: () => { if (!authoring.insertTable.disabled) openAuthoring('insertTable', authoring.insertTable, '', { docked: true }); },
                    },
                    {
                        id: 'menu-word-link',
                        label: 'Link…',
                        shortcut: window.CellBridgeCommands?.linkShortcut?.shortcut ?? 'Control+k Meta+k',
                        opensDialog: true,
                        disabled: controls.link.disabled,
                        run: () => clickIfEnabled(controls.link),
                    },
                    null,
                    {
                        id: 'menu-word-page-break',
                        label: 'Page break',
                        shortcut: 'Control+Enter Meta+Enter',
                        disabled: controls.pageBreak.disabled,
                        run: () => clickIfEnabled(controls.pageBreak),
                    },
                    {
                        id: 'menu-word-footnote',
                        label: 'Footnote',
                        shortcut: 'Control+Alt+f Meta+Alt+f',
                        disabled: noteEdit.button.disabled || !footnote,
                        run: () => footnote?.run(),
                    },
                    {
                        id: 'menu-word-endnote',
                        label: 'Endnote',
                        shortcut: 'Control+Alt+d Meta+Alt+d',
                        disabled: noteEdit.button.disabled || !endnote,
                        run: () => endnote?.run(),
                    },
                    null,
                    {
                        id: 'menu-word-toc',
                        label: 'Table of contents',
                        disabled: references.button.disabled,
                        run: () => clickIfEnabled(references.button),
                    },
                    {
                        id: 'menu-word-toc-options',
                        label: 'Manage table of contents…',
                        opensPanel: true,
                        disabled: references.options.disabled,
                        run: () => clickIfEnabled(references.options),
                    },
                    null,
                    {
                        id: 'menu-word-comment',
                        label: 'Comment',
                        shortcut: 'Control+Alt+m Meta+Alt+m',
                        disabled: review.comment.disabled,
                        run: () => addComment(),
                    },
                ];
            },
        },
        {
            id: 'format',
            label: 'Format',
            items: () => [
                {
                    label: 'Text',
                    submenu: () => [
                        markOption('bold', 'Bold', 'Control+b Meta+b'),
                        markOption('italic', 'Italic', 'Control+i Meta+i'),
                        markOption('underline', 'Underline', 'Control+u Meta+u'),
                        markOption('strike', 'Strikethrough'),
                        null,
                        scriptOption('superscript', 'Superscript'),
                        scriptOption('subscript', 'Subscript'),
                        null,
                        {
                            id: 'menu-word-font-family',
                            label: 'Font family…',
                            disabled: byId('font-family-button')?.disabled ?? controls.font.disabled,
                            run: () => clickIfEnabled(byId('font-family-button')),
                        },
                        {
                            id: 'menu-word-font-size',
                            label: 'Font size…',
                            disabled: controls.size.disabled,
                            run: () => { if (!controls.size.disabled) { controls.size.focus(); try { controls.size.showPicker?.(); } catch {} } },
                        },
                        {
                            id: 'menu-word-text-color',
                            label: 'Text color…',
                            disabled: controls.color.disabled,
                            run: () => clickIfEnabled(controls.color),
                        },
                        {
                            id: 'menu-word-custom-text-color',
                            label: 'Custom text color…',
                            opensPanel: true,
                            disabled: controls.color.disabled,
                            run: () => { if (!controls.color.disabled) window.CellBridgeColors?.openInSidePanel?.(controls.color, 'Custom text color'); },
                        },
                        {
                            id: 'menu-word-highlight',
                            label: 'Highlight color…',
                            disabled: controls.highlight.disabled,
                            run: () => clickIfEnabled(controls.highlight),
                        },
                        null,
                        {
                            id: 'menu-word-clear-format',
                            label: 'Clear formatting',
                            disabled: controls.clear.disabled,
                            run: () => { if (!controls.clear.disabled) { clearFormatting(view.state, view.dispatch); view.focus(); } },
                        },
                    ],
                },
                {
                    label: 'Paragraph styles',
                    submenu: () => {
                        const items = styleButtons.map(button => ({
                            id: 'menu-word-style-' + button.dataset.style,
                            label: button.textContent.trim(),
                            checked: button.getAttribute('aria-pressed') === 'true',
                            disabled: button.disabled,
                            run: () => clickIfEnabled(button),
                        }));
                        const editable = nativeStyles.get(currentStyle?.dataset.style)?.editable;
                        if (nativeStyles.size) {
                            items.push(null, {
                                id: 'menu-word-edit-style',
                                label: 'Edit current style…',
                                opensPanel: true,
                                disabled: editStyle.disabled || !editable,
                                run: () => openStyleEditor(nativeStyles.get(currentStyle?.dataset.style)),
                            });
                        }
                        return items;
                    },
                },
                {
                    label: 'Align & indent',
                    submenu: () => [
                        alignOption('left', 'Align left'),
                        alignOption('center', 'Center'),
                        alignOption('right', 'Align right'),
                        alignOption('justify', 'Justify'),
                        null,
                        {
                            id: 'menu-word-increase-indent',
                            label: 'Increase indent',
                            disabled: controls.increaseIndent.disabled,
                            run: () => clickIfEnabled(controls.increaseIndent),
                        },
                        {
                            id: 'menu-word-decrease-indent',
                            label: 'Decrease indent',
                            disabled: controls.decreaseIndent.disabled,
                            run: () => clickIfEnabled(controls.decreaseIndent),
                        },
                    ],
                },
                {
                    label: 'Line & paragraph spacing',
                    submenu: () => [
                        ...['1', '1.15', '1.5', '2'].map(val => ({
                            id: 'word-spacing-' + val,
                            label: val === '1' ? 'Single (1)' : val === '2' ? 'Double (2)' : val,
                            disabled: controls.spacing.disabled,
                            run: () => {
                                if (controls.spacing.disabled) return;
                                changeParagraph('lineSpacing', Number(val));
                                view?.focus();
                            },
                        })),
                        null,
                        {
                            id: 'menu-word-paragraph-settings',
                            label: 'Paragraph settings…',
                            opensPanel: true,
                            disabled: controls.spacing.disabled || Boolean(drafts.object),
                            run: () => openParagraphSettings(),
                        },
                    ],
                },
                {
                    label: 'Lists',
                    submenu: () => [
                        {
                            id: 'menu-word-bullets',
                            label: 'Bulleted list',
                            checked: controls.bullet.getAttribute('aria-pressed') === 'true',
                            disabled: controls.bullet.disabled,
                            run: () => { if (!controls.bullet.disabled) { listCommand('bullet')(view.state, view.dispatch); view.focus(); } },
                        },
                        {
                            id: 'menu-word-ordered',
                            label: 'Numbered list',
                            checked: controls.ordered.getAttribute('aria-pressed') === 'true',
                            disabled: controls.ordered.disabled,
                            run: () => { if (!controls.ordered.disabled) { listCommand('ordered')(view.state, view.dispatch); view.focus(); } },
                        },
                    ],
                },
                {
                    label: 'Columns',
                    submenu: columnItems,
                },
                null,
                {
                    id: 'menu-word-painter',
                    label: 'Format painter',
                    checked: controls.painter.getAttribute('aria-pressed') === 'true',
                    disabled: controls.painter.disabled,
                    run: () => clickIfEnabled(controls.painter),
                },
                {
                    id: 'menu-word-table-properties',
                    label: 'Table properties…',
                    aliases: 'table layout rows columns cells borders padding',
                    opensPanel: true,
                    disabled: authoring.layout.disabled,
                    run: () => clickIfEnabled(authoring.layout),
                },
            ],
        },
        {
            id: 'tools',
            label: 'Tools',
            items: () => [
                {
                    id: 'menu-word-review',
                    label: 'Review changes & comments',
                    checked: !review.panel.hidden,
                    opensPanel: true,
                    disabled: review.toggle.hidden,
                    run: () => {
                        const open = review.panel.hidden;
                        showPanel(open);
                        if (open) byId('review-heading')?.focus({ preventScroll: true });
                    },
                },
                {
                    id: 'menu-word-count',
                    label: 'Word count' + (controls.wordCount.value ? ' (' + controls.wordCount.value + ')' : ''),
                    run: () => {
                        const status = byId('word-story-status');
                        if (status) {
                            status.textContent = controls.wordCount.value || '0 words';
                            window.setTimeout(() => { if (status.textContent === (controls.wordCount.value || '0 words')) status.textContent = ''; }, 4000);
                        }
                    },
                },
            ],
        },
    ]);
}
