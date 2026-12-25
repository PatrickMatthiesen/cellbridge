import { DOMSerializer, TextSelection } from '../../word-engine.js';
import { retainTableBreaks } from '../../word-layout.js';
import { drafts, editing, objectEditsAvailable } from '../access.js';
import { captionEdit, cellEdit } from '../controls.js';
import { openReference } from '../objects/contents.js';
import { openObjectEdit } from '../objects/editor.js';
import { openAuthoring } from '../objects/insert.js';
import { openObjectMenu } from '../objects/menu.js';
import { bindPictureResize } from '../objects/pictures.js';
import { protectedHeadings } from '../outline.js';
import { openReviewItem } from '../review/cards.js';
import { showNotice } from '../save/notice.js';
import { sync } from '../session.js';
import { handleProtectedTableKey } from '../tables/navigation.js';
import { bindTableResize, tableSeparator } from '../tables/resize.js';
import { authoringCell, selectTableCell } from '../tables/selection.js';
import { isHeading } from './format.js';
import { protectedDOM } from './preview.js';
import { model } from './sources.js';

export function protectedView(node, editor, _, decorations) {
    const hitsOf = values => values.find(value => value.spec.hits)?.spec.hits;
    let cancelResize;
    const render = hits => {
        cancelResize?.();
        const dom = DOMSerializer.renderSpec(document, protectedDOM(node, hits)).dom;
        if (node.attrs.layout?.picture || node.attrs.layout?.table) cancelResize = bindPictureResize(node, dom);
        return dom;
    };
    let hits = hitsOf(decorations);
    const dom = render(hits);
    if (node.attrs.layout?.table) bindTableResize(node, dom);
    if (isHeading(node.attrs.style)) protectedHeadings.set(dom, node);
    const activate = event => {
        if (cellEdit.form.contains(event.target) || event.target.closest('[data-word-note]') || drafts.object) return;
        if (event.type === 'click' && event.detail && tableSeparator(event)) return;
        const cell = authoringCell(event.target);
        if (cell) selectTableCell(node, cell);
        const object = event.target.closest('[data-object-edit]');
        if (object) {
            const selection = document.getSelection();
            if (event.type === 'click' && selection && !selection.isCollapsed &&
                selection.containsNode(object, true)) return;
            const coords = event.type === 'click' && event.detail ? { left: event.clientX, top: event.clientY } : null;
            openObjectEdit(node, object, { coords });
            return;
        }
        const link = event.target.closest('[data-word-link]');
        if (link) {
            event.preventDefault();
            const destination = Number(link.dataset.wordLink);
            if (!Number.isSafeInteger(destination) || destination < 0) return;
            const target = editor.dom.querySelector('#word-bookmark-' + destination);
            if (!target) return;
            if (target.getAttribute('contenteditable') === 'false') {
                target.focus({ preventScroll: true });
            } else {
                const pos = editor.posAtDOM(target, 0);
                editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, pos)));
                editor.focus();
            }
            target.scrollIntoView({ block: 'start' });
            return;
        }
        if (dom.dataset.wordReference) {
            if (event.type !== 'click' || event.target.closest('.word-edit-reference') ||
                document.getSelection()?.isCollapsed) openReference(dom, node, dom.dataset.wordReference, event);
            return;
        }
        if (cell) {
            if (event.type === 'keydown') openAuthoring('layout', cell);
            else if (document.getSelection()?.isCollapsed) cell.focus({ preventScroll: true });
            return;
        }
        const items = model.reviewsBySource.get(model.sourceByKey.get(node.attrs.key));
        if (items) {
            if (editing.mode === 'viewing') return;
            const target = event.target.closest('[data-revision-id], [data-comment-id]');
            const item = items.find(item => item.id === (item.kind
                ? target?.dataset.revisionId : target?.dataset.commentId)) ?? items[0];
            openReviewItem(item);
        } else if (!sync.failure) showNotice(dom.title);
    };
    dom.addEventListener('click', activate);
    if (dom.dataset.wordReference === 'caption') dom.addEventListener('dblclick', activate);
    dom.addEventListener('contextmenu', event => openObjectMenu(node, event));
    dom.addEventListener('focusin', event => {
        if (drafts.object?.kind === 'text') return;
        const cell = authoringCell(event.target);
        if (cell) selectTableCell(node, cell);
    });
    dom.addEventListener('keydown', event => {
        if (cellEdit.form.contains(event.target) || captionEdit.editor.contains(event.target) || event.target.closest('[data-word-note]') ||
            event.isComposing || event.defaultPrevented) return;
        if (node.attrs.layout?.table && handleProtectedTableKey(node, dom, event)) {
            event.preventDefault();
            return;
        }
        if (!event.altKey && !event.ctrlKey && !event.metaKey &&
            (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10')) {
            if (!event.repeat) openObjectMenu(node, event);
            return;
        }
        if (event.key !== 'Enter' && event.key !== ' ') return;
        if (event.target.closest('[data-word-link]')) return;
        event.preventDefault();
        activate(event);
    });
    const renderedMode = editing.mode;
    const renderedObjectEdits = objectEditsAvailable();
    const renderedReviews = model.reviewsBySource.get(model.sourceByKey.get(node.attrs.key));
    return {
        dom,
        destroy() { cancelResize?.(); },
        // Let the browser select text in a table even when there are no edit
        // controls. ProseMirror otherwise snaps to the nearest body paragraph.
        stopEvent: event => event.type === 'keydown' || dom.dataset.wordReference === 'caption' ||
            Boolean(event.target.closest?.('[data-word-link], [data-word-note], .word-edit-reference, [data-object-edit], .word-picture-handle, [data-word-cell], #word-cell-edit')) ||
            (event.type === 'mousedown' && (editing.mode === 'suggesting' || node.attrs.layout?.table != null)),
        update(newNode, newDecorations) {
            if (!newNode.eq(node)) return false;
            if (drafts.object?.action === 'caption' && drafts.object.trigger === dom) return true;
            if ((drafts.object?.kind === 'text' || drafts.object?.action === 'note') && dom.contains(drafts.object.trigger)) return true;
            if (renderedMode !== editing.mode || renderedObjectEdits !== objectEditsAvailable() ||
                renderedReviews !== model.reviewsBySource.get(model.sourceByKey.get(node.attrs.key))) return false;
            const nextHits = hitsOf(newDecorations);
            if (nextHits !== hits) {
                const next = render(nextHits);
                if (node.attrs.layout?.table) retainTableBreaks(dom.firstElementChild, next.firstElementChild);
                dom.replaceChildren(...next.childNodes);
            }
            hits = nextHits;
            return true;
        },
    };
}
