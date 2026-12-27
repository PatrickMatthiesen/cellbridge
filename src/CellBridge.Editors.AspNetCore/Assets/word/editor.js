import { baseKeymap, EditorState, keymap, Plugin, Selection } from '../word-engine.js';
import { pagePlugin } from '../word-layout.js';
import { canSuggest, drafts, editing, editorIsEditable, inlineDraft, writeBlocked } from './access.js';
import { byId, controls } from './controls.js';
import { clipboardProps } from './document/clipboard.js';
import {
    clearDirectFormatting, documentEdge, enterParagraph, insertLineBreak, insertPageBreak, joinParagraphs,
    listCommand, markCommand,
} from './document/commands.js';
import { documentGuard } from './document/guard.js';
import { protectedView } from './document/protected-view.js';
import { searchKey, searchPlugin, updateFindControls } from './document/search.js';
import { nativeProtectedSelection } from './document/selection.js';
import { model } from './document/sources.js';
import { paragraphEdit } from './document/transactions.js';
import { openTableAtEdge } from './objects/editor.js';
import { bindPictureTransfers } from './objects/picture-transfer.js';
import { updateDocumentDetails } from './outline.js';
import { submitSuggestion } from './review/comments.js';
import { updateReviewControls } from './review/controls.js';
import { updateReviewPanel } from './review/panel.js';
import {
    applySuggestion, mapReviewDecorations, replaceSuggestion, reviewDecorations, suggestDelete, suggestInput,
    updateDraft,
} from './review/suggestions.js';
import { editorHistory, recordLocalChange } from './save/history.js';
import { showNotice, showProtectedNotice } from './save/notice.js';
import { updateSaveStatus } from './save/status.js';
import { applyHistory, historyShortcut } from './save/undo.js';
import { mountBodyView, session, sync, view } from './session.js';
import { tableArrowDirection } from './tables/navigation.js';
import { openLink } from './toolbar/links.js';
import { formatPainter, paintSelection } from './toolbar/painter.js';
import { updateToolbar } from './toolbar/toolbar.js';
import { editorScrollInsets } from './viewport.js';

export function mountEditor(doc) {
    byId('suggest-help').textContent =
        'Edit text in consecutive editable paragraphs. Submit with Ctrl or ⌘ + Enter. Cancel with Esc.';
    const joinBackward = joinParagraphs('backward');
    const joinForward = joinParagraphs('forward');
    const inputCommands = {
        insertParagraph: enterParagraph, insertLineBreak,
        deleteContentBackward: joinBackward, deleteContentForward: joinForward,
    };
    const startOfDocument = documentEdge(true);
    const shortcuts = keymap({
        Enter: enterParagraph,
        'Shift-Enter': insertLineBreak,
        // On focus ProseMirror treats a browser jump to position one as an accidental reset.
        // Record an explicit Home on the first line. Leave wrapped lines to the browser.
        Home: (state, dispatch, editor) => state.selection.$cursor?.index(0) === 0 &&
            editor.endOfTextblock('up') && startOfDocument(state, dispatch),
        'Mod-Home': startOfDocument,
        'Mod-End': documentEdge(false),
        Backspace: joinBackward,
        Delete: joinForward,
        'Mod-b': markCommand('bold'),
        'Mod-i': markCommand('italic'),
        'Mod-u': markCommand('underline'),
        'Mod-Space': clearDirectFormatting,
        'Shift-Mod-l': listCommand('bullet'),
        'Shift-Mod-8': listCommand('bullet'),
        'Shift-Mod-7': listCommand('ordered'),
    });
    mountBodyView(controls.editor, {
        state: EditorState.create({
            doc,
            plugins: [documentGuard(), editorHistory, searchPlugin(protectedView), new Plugin({
                props: { decorations: state => searchKey.getState(state).markers },
            }), pagePlugin(() => model.revision.layout?.page),
                shortcuts, keymap(baseKeymap)],
            selection: Selection.atStart(doc),
        }),
        editable: editorIsEditable,
        decorations: reviewDecorations,
        ...editorScrollInsets(),
        attributes: () => ({
            'aria-label': 'Document text', 'aria-multiline': 'true', 'aria-readonly': String(!editorIsEditable()),
            'aria-describedby': editing.mode === 'suggesting' ? 'suggest-help' : 'editor-help', role: 'textbox', tabindex: '0',
        }),
        ...clipboardProps,
        handleKeyDown(editor, event) {
            if (historyShortcut(event)) return true;
            if (formatPainter && event.key === 'Enter' && !event.isComposing && !editor.composing &&
                !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey) {
                paintSelection();
                return true;
            }
            if (!event.isComposing && !editor.composing && (window.CellBridgeCommands?.isLinkShortcut(event) ??
                (event.key.toLowerCase() === 'k' && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey))) {
                if (!event.repeat) openLink({ getBoundingClientRect: () => editor.coordsAtPos(editor.state.selection.head) });
                return true;
            }
            if (editing.mode === 'editing' && event.key === 'Enter' && (event.ctrlKey || event.metaKey) &&
                !event.shiftKey && !event.altKey && !event.isComposing && !editor.composing) {
                if (!event.repeat) insertPageBreak(editor.state, editor.dispatch);
                return true;
            }
            const direction = tableArrowDirection(event);
            if (direction && editing.canEdit && !writeBlocked() && !editor.composing &&
                document.getSelection()?.isCollapsed !== false) {
                const { doc, selection: { $cursor } } = editor.state;
                if ($cursor && $cursor.parent.isTextblock) {
                    const backward = direction === 'up';
                    const boundary = backward ? $cursor.before() : $cursor.after();
                    const adjacent = doc.resolve(boundary);
                    const table = backward ? adjacent.nodeBefore : adjacent.nodeAfter;
                    if (table?.attrs.layout?.table && editor.endOfTextblock(direction)) {
                        const pos = backward ? boundary - table.nodeSize : boundary;
                        if (openTableAtEdge(table, editor.nodeDOM(pos), direction)) return true;
                    }
                }
            }
            if (editing.mode !== 'suggesting' || event.isComposing || editor.composing) return false;
            if (event.key === 'Enter') {
                if (event.ctrlKey || event.metaKey) submitSuggestion();
                else if (canSuggest()) replaceSuggestion(editor, event.shiftKey ? ['\n'] : ['', '']);
                return true;
            }
            if (canSuggest() && (event.key === 'Backspace' || event.key === 'Delete') &&
                suggestDelete(editor, event.key === 'Backspace')) return true;
            return false;
        },
        handleDOMEvents: {
            // ProseMirror cannot represent text positions inside a protected block.
            copy: () => Boolean(nativeProtectedSelection()),
            beforeinput(editor, event) {
                if (event.inputType === 'historyUndo' || event.inputType === 'historyRedo') {
                    event.preventDefault();
                    if (event.cancelable && !event.isComposing) applyHistory(event.inputType === 'historyUndo');
                    return true;
                }
                if (editing.mode === 'suggesting') return suggestInput(editor, event);
                if (!editing.canEdit || !event.cancelable || event.isComposing || editor.composing) return false;
                if (!Object.hasOwn(inputCommands, event.inputType)) return false;
                const handled = inputCommands[event.inputType](editor.state, editor.dispatch, editor);
                if (handled) event.preventDefault();
                return handled;
            },
            compositionend() {
                queueMicrotask(() => { if (inlineDraft()) updateDraft(); });
                return false;
            },
        },
        dispatchTransaction(transaction) {
            if (editing.mode === 'suggesting' && transaction.docChanged) {
                applySuggestion(transaction, updateReviewControls);
                return;
            }
            const previous = view.state;
            const { state, transactions } = previous.applyTransaction(transaction);
            const edit = paragraphEdit(transactions);
            if (edit) mapReviewDecorations(previous.doc, state.doc, transactions);
            view.updateState(state);
            if (transaction.docChanged && !transactions.length) showProtectedNotice();
            if (transactions.some(tr => tr.docChanged)) {
                recordLocalChange(transaction, previous, state);

                if (!sync.failure?.conflict) {
                    sync.failure = null;
                    showNotice();
                }
                updateDocumentDetails(previous.doc, edit);
                if (drafts.comment) updateReviewPanel();
                updateSaveStatus();
                if (!sync.failure) session.changed();
                else session.checkpointDraft?.();
            }
            updateToolbar();
            if (searchKey.getState(state).query || transaction.getMeta(searchKey)) updateFindControls();
        },
    });
    bindPictureTransfers();
}
