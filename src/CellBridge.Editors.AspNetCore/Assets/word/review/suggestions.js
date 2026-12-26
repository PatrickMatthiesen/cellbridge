import { Decoration, DecorationSet, DOMSerializer, Fragment, PluginKey, TextSelection } from '../../word-engine.js';
import { canSuggest, drafts, editing, inlineDraft, objectEditsAvailable, writeBlocked } from '../access.js';
import { controls, element, review, suggestion } from '../controls.js';
import { schema } from '../document/schema.js';
import { updateFindControls } from '../document/search.js';
import { nativeFormattingTargetIsProtected } from '../document/selection.js';
import { nextParagraphAttrs } from '../document/serialization.js';
import { model } from '../document/sources.js';
import { inlineEdit } from '../document/transactions.js';
import { updateDocumentDetails } from '../outline.js';
import { editorHistory, updateHistoryButtons } from '../save/history.js';
import { showNotice } from '../save/notice.js';
import { view } from '../session.js';

const suggestionSelection = new PluginKey('suggestionSelection');
const bookmarked = block => block.attrs.layout?.bookmark != null;

function draftSize(doc) {
    return drafts.review.originals.length + doc.childCount - drafts.review.originalState.doc.childCount;
}

function suggestSelection({ doc }, { $from, $to }) {
    if (!$from.parent.isTextblock || !$to.parent.isTextblock || nativeFormattingTargetIsProtected()) return null;
    const index = $from.index(0);
    const last = $to.index(0);
    if (inlineDraft()) {
        return index >= drafts.review.index && last < drafts.review.index + draftSize(doc) ? { index, last } : null;
    }
    const firstSource = model.sourceByKey.get($from.parent.attrs.key);
    for (let i = index; i <= last; i++) {
        const block = doc.child(i);
        const source = model.sourceByKey.get(block.attrs.key);
        if (!block.isTextblock || block.attrs.notes?.length || source == null || source !== firstSource + i - index) return null;
    }
    return { index, last };
}

export function suggestionTarget(tr, state) {
    if (!canSuggest()) return null;
    const active = inlineDraft();
    const selection = active
        ? { index: drafts.review.index, last: drafts.review.index + draftSize(state.doc) - 1 }
        : suggestSelection(state, tr.getMeta(suggestionSelection) ?? state.selection);
    if (!selection) return null;
    let { index, last } = selection;
    const delta = tr.doc.childCount - state.doc.childCount;
    // Exclude retained bookmark nodes before opening the draft. Later edits
    // stay on the same side even if pasted text repeats the heading.
    if (!active && index < last) {
        for (let i = index; i < last && state.doc.child(i) === tr.doc.maybeChild(i); i++) {
            if (bookmarked(state.doc.child(i))) index = i + 1;
        }
        for (let i = last; i > index && state.doc.child(i) === tr.doc.maybeChild(i + delta); i--) {
            if (bookmarked(state.doc.child(i))) last = i - 1;
        }
    }
    const end = last + 1 + delta;
    if (end <= index || !tr.doc.child(index).sameMarkup(state.doc.child(index)) ||
        tr.doc.children.some((block, i) => {
            if (i < index) return !block.eq(state.doc.child(i));
            if (i >= end) return !block.eq(state.doc.child(i - delta));
            return !block.isTextblock || block.textContent.includes(suggestionSeparator);
        })) return null;
    const original = state.doc.children.slice(index, last + 1);
    const text = suggestionText(tr.doc.children.slice(index, end));
    if (suggestionText(original) === text) return null;
    return { index, original, range: selection.index !== selection.last };
}

export function replaceSuggestion(editor, lines, selection = editor.state.selection) {
    const { state } = editor;
    const target = suggestSelection(state, selection);
    if (!target) {
        showSuggestionNotice();
        return;
    }
    const { $from, $to } = selection;
    if ($from.sameParent($to) && lines.length === 1) {
        editor.dispatch(state.tr.insertText(lines[0], $from.pos, $to.pos).scrollIntoView());
        return;
    }
    const prefix = $from.parent.content.cut(0, $from.parentOffset);
    const suffix = $to.parent.content.cut($to.parentOffset);
    const original = state.doc.children.slice(target.index, target.last + 1);
    const text = $from.parent.textContent.slice(0, $from.parentOffset) + lines.join(suggestionSeparator) +
        $to.parent.textContent.slice($to.parentOffset);
    const { first, last } = suggestionSpan(original, suggestionText(original), text);
    const anchor = original[first.index];
    const marks = first.index ? anchor.firstChild?.marks : state.storedMarks ?? $from.marks();
    const delta = lines.length - original.length;
    const blocks = lines.map((line, i) => {
        // Keep the keys, styles and bookmark targets outside the actual replacement.
        if (i < first.index) return original[i];
        if (i > last.index + delta) return original[i - delta];
        let content = line ? Fragment.from(schema.text(line, marks)) : Fragment.empty;
        if (i === 0) content = prefix.append(content);
        if (i === lines.length - 1) content = content.append(suffix);
        return i === first.index ? anchor.copy(content) : schema.nodes.paragraph.create(nextParagraphAttrs(anchor.attrs), content);
    });
    const pos = $from.before();
    const tr = state.tr.replaceWith(pos, $to.after(), blocks);
    const caret = pos + blocks.reduce((size, block) => size + block.nodeSize, 0) - 1 - suffix.size;
    tr.setSelection(TextSelection.create(tr.doc, caret))
        .setMeta(suggestionSelection, selection);
    editor.dispatch(tr.scrollIntoView());
}

// The separator distinguishes paragraph marks from soft breaks inside a paragraph.
export const suggestionSeparator = '\0';
export const suggestionText = blocks => blocks.map(block => block.textContent).join(suggestionSeparator);
export const suggestedBlocks = doc => doc.children.slice(drafts.review.index, drafts.review.index + draftSize(doc));
export const suggestionLabel = () => drafts.review.originals.length === 1 && draftSize(view.state.doc) === 1 ? 'paragraph' : 'text';

function suggestionPoint(blocks, offset) {
    for (let index = 0; index < blocks.length; index++) {
        const length = blocks[index].content.size;
        if (offset <= length) return { index, offset };
        offset -= length + 1;
    }
}

// Match the server's contiguous text replacement, including UTF-16 surrogate boundaries.
function suggestionRange(blocks, before, after) {
    let start = 0;
    let oldEnd = before.length;
    let newEnd = after.length;
    // Reserve an intact bookmarked suffix before matching the prefix. A new
    // paragraph just before a heading may start with the heading's own text.
    for (let i = blocks.length - 1, end = after.length; i > 0; i--) {
        const paragraph = suggestionSeparator + blocks[i].textContent;
        if (!after.endsWith(paragraph, end)) break;
        end -= paragraph.length;
        if (bookmarked(blocks[i])) {
            newEnd = end;
            oldEnd = before.length - (after.length - end);
        }
    }
    const splitsSurrogate = (text, offset) => offset > 0 && /[\uDC00-\uDFFF]/.test(text.charAt(offset));
    while (start < oldEnd && start < newEnd && before[start] === after[start]) start++;
    if (splitsSurrogate(before, start) || splitsSurrogate(after, start)) start--;
    while (oldEnd > start && newEnd > start && before[oldEnd - 1] === after[newEnd - 1]) {
        oldEnd--;
        newEnd--;
    }
    if (splitsSurrogate(before, oldEnd) || splitsSurrogate(after, newEnd)) {
        oldEnd++;
        newEnd++;
    }
    return { start, oldEnd, newEnd };
}

export function suggestionSpan(blocks, initial, text) {
    const { start, oldEnd, newEnd } = suggestionRange(blocks, initial, text);
    return { start, newEnd, first: suggestionPoint(blocks, start), last: suggestionPoint(blocks, oldEnd) };
}

function decorateSuggestion(decorations, doc) {
    const blocks = suggestedBlocks(doc);
    const { start, oldEnd, newEnd } = suggestionRange(drafts.review.originals, drafts.review.initial, suggestionText(blocks));
    const first = suggestionPoint(blocks, start);
    const last = suggestionPoint(blocks, newEnd);
    const posAt = index => doc.resolve(0).posAtIndex(drafts.review.index + index);
    const from = posAt(first.index) + 1 + first.offset;
    for (let index = first.index; index <= last.index; index++) {
        const pos = posAt(index) + 1;
        const left = index === first.index ? first.offset : 0;
        const right = index === last.index ? last.offset : blocks[index].content.size;
        if (right > left) decorations.push(Decoration.inline(pos + left, pos + right, { class: 'suggest-insert' }));
        if (index < last.index) {
            decorations.push(Decoration.widget(pos + right, () => element('ins', '¶', 'suggest-insert'),
                { key: `suggest-break-${index}`, ignoreSelection: true }));
        }
    }
    if (oldEnd > start) {
        decorations.push(Decoration.widget(from, () => {
            const deleted = element('del', '', 'suggest-delete');
            const first = suggestionPoint(drafts.review.originals, start);
            const last = suggestionPoint(drafts.review.originals, oldEnd);
            const serializer = DOMSerializer.fromSchema(schema);
            for (let index = first.index; index <= last.index; index++) {
                const block = drafts.review.originals[index];
                const left = index === first.index ? first.offset : 0;
                const right = index === last.index ? last.offset : block.content.size;
                if (index > first.index) deleted.append('¶');
                deleted.append(serializer.serializeFragment(block.content.cut(left, right)));
            }
            return deleted;
        }, { key: `suggest-delete-${start}-${oldEnd}`, side: -1, marks: [], ignoreSelection: true }));
    }
    decorations.push(Decoration.widget(posAt(blocks.length), suggestion.actions, {
        key: 'suggest-actions', side: -1, stopEvent: () => true, ignoreSelection: true,
    }));
}

let reviewDecorationCache;

export function mapReviewDecorations(before, after, transactions) {
    if (reviewDecorationCache?.doc !== before || reviewDecorationCache.draft) return;
    for (const tr of transactions) {
        if (tr.docChanged && inlineEdit(tr).textChanged) {
            reviewDecorationCache.decorations = reviewDecorationCache.decorations.map(tr.mapping, tr.doc);
        }
    }
    reviewDecorationCache.doc = after;
}

export function reviewDecorations({ doc }) {
    const decorations = [];
    const editable = objectEditsAvailable();
    const activeDraft = inlineDraft() ? drafts.review : null;
    const cached = reviewDecorationCache;
    if (cached?.doc === doc && cached.mode === editing.mode && cached.editable === editable &&
        cached.reviews === model.reviewsBySource && cached.draft === activeDraft) return cached.decorations;
    doc.forEach((block, pos) => {
        const end = pos + block.nodeSize;
        if (editable && !block.isTextblock && (block.attrs.layout?.table || block.attrs.layout?.picture?.canEdit)) {
            decorations.push(Decoration.node(pos, end, { 'data-editable-objects': '' }));
        }
        const items = !block.isTextblock && model.reviewsBySource.get(model.sourceByKey.get(block.attrs.key));
        if (items) {
            const attrs = editing.mode === 'editing' ? {} : { 'data-review-mode': editing.mode };
            decorations.push(Decoration.node(pos, end, attrs, { items }));
        }
    });
    if (activeDraft) decorateSuggestion(decorations, doc);
    reviewDecorationCache = {
        doc, mode: editing.mode, editable, reviews: model.reviewsBySource, draft: activeDraft,
        decorations: DecorationSet.create(doc, decorations),
    };
    return reviewDecorationCache.decorations;
}

export function updateDraft() {
    controls.copy.textContent = `Copy suggested ${suggestionLabel()}`;
    suggestion.submit.disabled = editing.reviewing || writeBlocked() || view.composing ||
        suggestionText(suggestedBlocks(view.state.doc)) === drafts.review.initial;
    suggestion.cancel.disabled = editing.reviewing;
}

export function suggestInput(editor, event) {
    if (!canSuggest() || !event.cancelable || event.isComposing || editor.composing) return false;
    const type = event.inputType;
    const state = editor.state;
    if (type === 'deleteContentBackward' || type === 'deleteContentForward') {
        if (!nativeFormattingTargetIsProtected() && !suggestDelete(editor, type === 'deleteContentBackward')) return false;
        event.preventDefault();
        return true;
    }
    const selected = suggestSelection(state, state.selection);
    if (type.startsWith('format') || !selected) {
        event.preventDefault();
        if (!type.startsWith('format')) showSuggestionNotice();
        return true;
    }
    let lines;
    if (type === 'insertParagraph') lines = ['', ''];
    else if (type === 'insertLineBreak') lines = ['\n'];
    else if (selected.index !== selected.last) {
        if (type.startsWith('delete')) lines = [''];
        else if (type.startsWith('insert') && event.data != null) lines = event.data.replace(/\r\n?/g, '\n').split('\n');
    }
    if (lines) {
        event.preventDefault();
        replaceSuggestion(editor, lines);
        return true;
    }
    return false;
}

export function suggestDelete(editor, backward) {
    const { state } = editor;
    const { $from, $to, empty } = state.selection;
    if (!empty && !$from.sameParent($to)) {
        replaceSuggestion(editor, ['']);
        return true;
    }
    if (!empty || !$from.parent.isTextblock ||
        $from.parentOffset !== (backward ? 0 : $from.parent.content.size)) return false;
    const boundary = state.doc.resolve(backward ? $from.before() : $from.after());
    const { nodeBefore, nodeAfter } = boundary;
    if (!nodeBefore || !nodeAfter) return false;
    if (!nodeBefore.isTextblock || !nodeAfter.isTextblock) {
        showSuggestionNotice();
        return true;
    }
    replaceSuggestion(editor, [''], TextSelection.create(state.doc, boundary.pos - 1, boundary.pos + 1));
    return true;
}

function showSuggestionNotice(containsBookmark = false) {
    if (writeBlocked()) return;
    if (containsBookmark || bookmarked(view.state.selection.$from.parent)) {
        review.status.textContent = editing.allowEditing
            ? 'Edit bookmarked text in Editing mode or open the document in Word to suggest changes.'
            : 'Open the document in Word to suggest changes to bookmarked text.';
    } else {
        review.status.textContent = inlineDraft() ? 'Submit or cancel this suggestion before editing outside its paragraphs.'
            : 'To suggest a change, select text in consecutive editable paragraphs.';
    }
    showNotice(review.status.textContent);
}

export function applySuggestion(transaction, onStart) {
    const originalState = view.state;
    const target = suggestionTarget(transaction, originalState);
    if (!target || target.original.some(bookmarked)) {
        showSuggestionNotice(Boolean(target));
        return;
    }
    const starting = !inlineDraft();
    let state = originalState;
    if (starting) {
        const { index, original, range } = target;
        drafts.review = { key: original[0].attrs.key, change: { kind: 'suggest' }, index, originals: original, range,
            initial: suggestionText(original), originalState };
        // Give the draft its own undo history. Cancel restores the original editor state.
        state = state.reconfigure({ plugins: state.plugins.filter(plugin => plugin !== editorHistory) })
            .reconfigure({ plugins: state.plugins });
        suggestion.actions.hidden = false;
    }
    view.updateState(state.apply(transaction));
    updateDocumentDetails(originalState.doc, inlineEdit(transaction));
    showNotice();
    if (starting) onStart();
    else {
        updateDraft();
        updateHistoryButtons();
    }
    updateFindControls();
}
