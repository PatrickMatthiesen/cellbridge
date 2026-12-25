import {
    closeHistory, EditorState, EditorView, history, Selection, TextSelection, toggleMark,
} from '../../word-engine.js';
import { cellWritable, drafts } from '../access.js';
import { cellEdit, cellLabel } from '../controls.js';
import { schema } from '../document/schema.js';
import { runContent } from '../document/serialization.js';
import { updateObjectControls } from '../objects/controls.js';
import { applyHistory } from '../save/undo.js';
import { updateMarkButtons } from '../toolbar/toolbar.js';
import { editorScrollInsets } from '../viewport.js';

export function focusCellEditor() {
    const rich = drafts.object?.rich;
    if (rich?.editable) rich.focus();
    else (rich?.dom ?? cellEdit.input).focus({ preventScroll: true });
}

export function toggleCellMark(name) {
    const { rich } = drafts.object;
    if (!cellWritable(drafts.object) || rich.composing) return;
    toggleMark(schema.marks[name], null, { removeWhenPresent: false })(rich.state, tr => rich.dispatch(closeHistory(tr)));
}

export function mountRichCell(pending, paragraph, direction, applyCellText) {
    // This paragraph's source run numbers are local to the cell, independent
    // of the body's source mapping, which can change during a save.
    pending.paragraph = paragraph;
    pending.sources = new Map();
    const content = runContent(paragraph.runs, pending.key, pending.sources);
    const block = schema.nodes.paragraph.create({ key: pending.key }, content);
    const doc = schema.nodes.doc.create(null, block);
    pending.initial = doc;
    const selection = direction === 'up' ? Selection.atEnd(doc) : direction === 'down' ? Selection.atStart(doc)
        : TextSelection.create(doc, 1, block.content.size + 1);
    const writable = () => cellWritable(pending);
    cellEdit.input.hidden = true;
    cellEdit.input.removeAttribute('aria-label');
    pending.rich = new EditorView(dom => cellEdit.input.after(dom), {
        state: EditorState.create({ doc, selection, plugins: [history()] }),
        editable: writable,
        attributes: () => ({
            id: 'word-cell-rich', role: 'textbox', tabindex: '0', 'aria-label': cellLabel,
            'aria-multiline': 'true', 'aria-readonly': String(!writable()),
            'aria-describedby': 'word-cell-edit-help word-cell-rich-help', 'aria-keyshortcuts': 'Alt+F10',
        }),
        ...editorScrollInsets(),
        nodeViews: {
            paragraph() {
                const dom = document.createElement(pending.trigger.localName);
                dom.style.cssText = pending.trigger.style.cssText;
                return { dom, contentDOM: dom };
            },
        },
        handleDOMEvents: {
            drop(_, event) { event.preventDefault(); return true; },
            paste(editor, event) {
                event.preventDefault();
                // Use destination marks only. Never import links, HTML or run IDs.
                const text = event.clipboardData?.getData('text/plain').replace(/\r\n?/g, '\n');
                if (!text || !writable()) return true;
                if (/[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]/u.test(text)) {
                    cellEdit.error.textContent = 'The clipboard contains characters Word cannot save.';
                    return true;
                }
                editor.dispatch(closeHistory(editor.state.tr.insertText(text)).scrollIntoView());
                return true;
            },
            beforeinput(editor, event) {
                if (event.isComposing || editor.composing || !event.cancelable) return false;
                const type = event.inputType;
                const mark = { formatBold: 'bold', formatItalic: 'italic', formatUnderline: 'underline',
                    formatStrikeThrough: 'strike' }[type];
                if (type !== 'insertParagraph' && type !== 'insertLineBreak' && type !== 'historyUndo' &&
                    type !== 'historyRedo' && !type.startsWith('format') && !type.startsWith('insertFromPaste') &&
                    type !== 'insertFromDrop') return false;
                event.preventDefault();
                if (!writable()) return true;
                if (type === 'insertParagraph') applyCellText();
                else if (type === 'insertLineBreak') editor.dispatch(editor.state.tr.insertText('\n').scrollIntoView());
                else if (type === 'historyUndo' || type === 'historyRedo') applyHistory(type === 'historyUndo');
                else if (mark) toggleCellMark(mark);
                return true;
            },
        },
        dispatchTransaction(tr) {
            if (drafts.object !== pending) return;
            if (tr.docChanged) {
                const tooLong = tr.doc.firstChild.content.size > cellEdit.input.maxLength;
                if (!writable() || tooLong || tr.doc.childCount !== 1 || !tr.doc.firstChild.isTextblock) {
                    if (tooLong) cellEdit.error.textContent = 'Use no more than 32,768 characters in a table paragraph.';
                    // Restore any DOM changes from native typing or composition.
                    this.updateState(this.state);
                    return;
                }
                cellEdit.error.textContent = '';
            }
            this.updateState(this.state.apply(tr));
            if (tr.docChanged) updateObjectControls();
            else updateMarkButtons(this.state, writable());
        },
    });
}
