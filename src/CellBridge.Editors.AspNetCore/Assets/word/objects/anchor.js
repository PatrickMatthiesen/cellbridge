import { controls } from '../controls.js';
import { blockText } from '../document/blocks.js';
import { schema } from '../document/schema.js';
import { session, view } from '../session.js';
import { selectedTableCell } from '../tables/selection.js';

export function insertionAnchor() {
    if (view.dom.contains(selectedTableCell?.cell)) return { key: selectedTableCell.key };
    const { doc, selection: { $to, empty } } = view.state;
    // Paragraphs contain only text, so ProseMirror and the Word edit use
    // the same UTF-16 offsets even across formatted runs.
    if (empty && $to.parent.type === schema.nodes.paragraph && $to.parentOffset < $to.parent.content.size) {
        return { key: $to.parent.attrs.key, offset: $to.parentOffset, anchorText: blockText($to.parent) };
    }
    const index = $to.index(0) - ($to.depth === 0 ? 1 : 0);
    return { key: doc.maybeChild(Math.max(0, index))?.attrs.key };
}

export function insertionMoved(pending) {
    const current = insertionAnchor();
    return current.key !== pending.key || current.offset !== pending.offset || current.anchorText !== pending.anchorText;
}

export async function flushObjectChanges() {
    if (!await session.flush({ explicit: true })) {
        const message = session.saveBlock || controls.noticeText.textContent ||
            'Save the pending document changes before trying again.';
        throw new Error(message);
    }
}
