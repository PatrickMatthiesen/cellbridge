import { Selection, TextSelection } from '../../word-engine.js';
import { view } from '../session.js';
import { blockText } from './blocks.js';
import { schema } from './schema.js';

export function touchesProtected(doc, from, to) {
    let protectedBlock = false;
    doc.nodesBetween(from, to, node => {
        if (node.type === schema.nodes.protected) protectedBlock = true;
        return false;
    });
    return protectedBlock;
}

export function protectedPreview(node) {
    const element = node?.nodeType === Node.ELEMENT_NODE ? node : node?.parentElement;
    const preview = element?.closest('[contenteditable="false"]');
    return preview && preview.parentNode === view.dom ? preview : null;
}

export function nativeFormattingTargetIsProtected() {
    const native = document.getSelection();
    return Boolean(protectedPreview(document.activeElement) ||
        protectedPreview(native?.anchorNode) || protectedPreview(native?.focusNode));
}

export function protectedFormattingTarget(state) {
    return nativeFormattingTargetIsProtected() ||
        touchesProtected(state.doc, state.selection.from, state.selection.to);
}

function refreshPosition(doc, $pos) {
    let index = Math.min($pos.index(0), doc.childCount);
    if ($pos.parent.isTextblock) {
        const text = $pos.parent.textContent;
        const block = doc.maybeChild(index);
        if (!block?.isTextblock || block.textContent !== text) {
            // An unchanged paragraph can move when a peer inserts or removes an earlier block.
            const matches = doc.children.filter(block => block.isTextblock && block.textContent === text);
            if (matches.length === 1 &&
                $pos.doc.children.filter(block => block.isTextblock && block.textContent === text).length === 1) {
                index = doc.children.indexOf(matches[0]);
            }
        }
    }
    const start = doc.resolve(0).posAtIndex(index);
    const block = doc.maybeChild(index);
    const offset = $pos.depth && block?.isTextblock ? 1 + Math.min($pos.parentOffset, block.content.size) : 0;
    return doc.resolve(start + offset);
}

export function nativeProtectedSelection() {
    const selection = document.getSelection();
    if (selection?.rangeCount !== 1 || selection.isCollapsed) return null;
    const { anchorNode, focusNode } = selection;
    const dom = protectedPreview(anchorNode);
    if (!dom?.contains(focusNode)) return null;
    const pos = view.posAtDOM(dom, 0);
    const block = view.state.doc.nodeAt(pos);
    return block?.type === schema.nodes.protected ? { selection, dom, block } : null;
}

function uniqueProtectedPosition(doc, original) {
    // Source indexes can shift when a peer inserts or removes a paragraph.
    const text = blockText(original);
    let position = null;
    let matches = 0;
    doc.forEach((block, pos) => {
        if (block.type === schema.nodes.protected && block.attrs.reason === original.attrs.reason &&
            blockText(block) === text) {
            position = pos;
            matches++;
        }
    });
    return matches === 1 ? position : null;
}

export function captureProtectedSelection() {
    const native = nativeProtectedSelection();
    if (!native) return null;
    const { selection, dom, block } = native;
    const anchor = previewTextOffset(dom, selection.anchorNode, selection.anchorOffset);
    const focus = previewTextOffset(dom, selection.focusNode, selection.focusOffset);
    return {
        block, dom, text: previewText(dom), anchor, focus,
        unique: uniqueProtectedPosition(view.state.doc, block) !== null,
    };
}

function* previewTextNodes(dom) {
    const walker = document.createTreeWalker(dom, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, node => {
        if (node.nodeType === Node.TEXT_NODE) return NodeFilter.FILTER_ACCEPT;
        return node.matches('.word-repeated-header, #word-cell-edit') ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_SKIP;
    });
    for (let node = walker.nextNode(); node; node = walker.nextNode()) yield node;
}

function previewText(dom) {
    if (!dom.classList.contains('word-table-wrap')) return dom.textContent;
    return Array.from(previewTextNodes(dom), node => node.data).join('');
}

export function previewTextOffset(dom, node, offset) {
    const range = document.createRange();
    range.selectNodeContents(dom);
    range.setEnd(node, offset);
    if (!dom.classList.contains('word-table-wrap')) return range.toString().length;
    let length = 0;
    for (const text of previewTextNodes(dom)) {
        if (range.comparePoint(text, 0) > 0) break;
        if (text === node) return length + offset;
        length += text.length;
    }
    return length;
}

export function previewTextPosition(dom, offset) {
    for (const node of previewTextNodes(dom)) {
        if (offset <= node.length) return [node, offset];
        offset -= node.length;
    }
    return null;
}

export function refreshedProtectedPreview(saved) {
    if (!saved?.unique) return null;
    const pos = uniqueProtectedPosition(view.state.doc, saved.block);
    const dom = pos === null ? null : view.nodeDOM(pos);
    return dom && previewText(dom) === saved.text ? dom : null;
}

export function refreshedSelection(doc, selection, protectedSelection) {
    const head = refreshPosition(doc, selection.$head);
    if (protectedSelection) return Selection.near(head);
    if (selection instanceof TextSelection) {
        return TextSelection.between(selection.empty ? head : refreshPosition(doc, selection.$anchor), head);
    }
    const saved = selection.toJSON();
    return saved.type === 'all' ? Selection.fromJSON(doc, saved) : Selection.near(head);
}
