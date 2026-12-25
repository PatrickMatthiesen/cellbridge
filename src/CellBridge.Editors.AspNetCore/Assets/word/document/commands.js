import { closeHistory, Selection, TextSelection, toggleMark } from '../../word-engine.js';
import { editing, writeBlocked } from '../access.js';
import { showProtectedNotice } from '../save/notice.js';
import { view } from '../session.js';
import { headingLevel } from './blocks.js';
import {
    directParagraphSettings, formatting, highlightColors, maxTwips, paragraphGeometry, sameParagraphSettings,
    sameSpacing, settingLocks,
} from './format.js';
import { schema } from './schema.js';
import { protectedFormattingTarget, touchesProtected } from './selection.js';
import { allocateKey, nextParagraphAttrs } from './serialization.js';
import { model } from './sources.js';

export function insertLineBreak(state, dispatch) {
    const { from, to } = state.selection;
    if (touchesProtected(state.doc, from, to)) {
        if (dispatch) showProtectedNotice();
    } else if (dispatch && editing.canEdit) {
        dispatch(state.tr.insertText('\n').scrollIntoView());
    }
    return true;
}

export function enterParagraph(state, dispatch) {
    const { from, to } = state.selection;
    if (touchesProtected(state.doc, from, to)) {
        if (dispatch) showProtectedNotice();
        return true;
    }
    const tr = state.tr.deleteSelection();
    const { $from } = tr.selection;
    if (!$from.parent.isTextblock) return true;
    const block = $from.parent;
    if (block.attrs.list && !block.content.size) {
        tr.setNodeMarkup($from.before(), null, { ...block.attrs, list: null });
        if (dispatch) dispatch(tr.scrollIntoView());
        return true;
    }
    const atEnd = $from.parentOffset === block.content.size;
    const atStart = $from.parentOffset === 0;
    const style = headingLevel(block) && (atEnd || atStart) ? 'normal' : block.attrs.style;
    const attrs = nextParagraphAttrs(block.attrs, style);
    if (atStart && !atEnd) {
        tr.insert($from.before(), schema.nodes.paragraph.create(attrs));
        tr.setSelection(TextSelection.create(tr.doc, $from.before() + 1));
    } else {
        tr.split($from.pos, 1, [{ type: schema.nodes.paragraph, attrs }]);
        tr.setSelection(TextSelection.create(tr.doc, $from.pos + 2));
    }
    const marks = withoutOrigin(state.storedMarks ?? state.selection.$from.marks());
    if (marks.length) tr.ensureMarks(marks);
    if (dispatch) dispatch(tr.scrollIntoView());
    return true;
}

export function insertPageBreak(state, dispatch) {
    if (!editing.canEdit || writeBlocked() || view.composing || protectedFormattingTarget(state)) return false;
    const target = state.selection.$from.parent;
    if (!target.isTextblock || target.attrs.settingLocks & settingLocks.pageBreakBefore) return false;
    if (!dispatch) return true;

    const tr = state.tr.deleteSelection();
    const { $from } = tr.selection;
    const block = $from.parent;
    const { attrs } = block;
    if (!block.isTextblock || attrs.settingLocks & settingLocks.pageBreakBefore) return false;
    const layout = attrs.layout?.bookmark == null ? attrs.layout : { paragraph: attrs.layout.paragraph };
    const newBlock = { ...attrs, layout, key: allocateKey(), splitFromKey: model.sourceByKey.has(attrs.key) ? attrs.key : attrs.splitFromKey };
    const withBreak = attrs => ({ ...attrs, settings: { ...attrs.settings, pageBreakBefore: true } });
    if ($from.parentOffset === 0 && block.content.size) {
        tr.insert($from.before(), schema.nodes.paragraph.create(newBlock));
        tr.setNodeMarkup($from.before() + 2, null, withBreak(attrs));
    } else {
        tr.split($from.pos, 1, [{ type: schema.nodes.paragraph, attrs: withBreak(newBlock) }]);
    }
    tr.setSelection(TextSelection.create(tr.doc, $from.pos + 2));
    const marks = withoutOrigin(state.storedMarks ?? state.selection.$from.marks());
    if (marks.length) tr.ensureMarks(marks);
    dispatch(closeHistory(tr).scrollIntoView());
    dispatch(closeHistory(view.state.tr));
    return true;
}

export function joinParagraphs(direction) {
    return (state, dispatch) => {
        const { $cursor } = state.selection;
        if (!$cursor) return false;
        const backward = direction === 'backward';
        if ($cursor.parentOffset !== (backward ? 0 : $cursor.parent.content.size)) return false;
        const pos = backward ? $cursor.before() : $cursor.after();
        const { nodeBefore: left, nodeAfter: right } = state.doc.resolve(pos);
        if (!left?.isTextblock || !right?.isTextblock) return false;
        if (dispatch) {
            const tr = state.tr.join(pos);
            if (!model.sourceByKey.has(left.attrs.key) && model.sourceByKey.has(right.attrs.key)) {
                const attrs = left.content.size ? { ...left.attrs, key: right.attrs.key } : right.attrs;
                const settings = left.content.size || right.attrs.settings?.pageBreakBefore !== true
                    ? attrs.settings : directParagraphSettings({
                        ...attrs.settings, pageBreakBefore: left.attrs.settings?.pageBreakBefore,
                    });
                tr.setNodeMarkup(pos - left.nodeSize, null, { ...attrs, settings });
            }
            tr.setSelection(TextSelection.create(tr.doc, pos - 1));
            dispatch(tr.scrollIntoView());
        }
        return true;
    };
}

export function withoutOrigin(marks) {
    return schema.marks.origin.removeFromSet(marks);
}

export function applyTextFormatting(tr, changes, from = tr.selection.from, to = tr.selection.to) {
    const $cursor = from === to ? tr.selection.$cursor : null;
    for (const [name, value] of Object.entries(changes)) {
        const type = schema.marks[name];
        if (name === 'highlight') {
            const mark = type.create({ value: value ?? 'none' });
            const colored = marks => Boolean(highlightColors[type.isInSet(marks)?.attrs.value]);
            if ($cursor) {
                if (value !== null || colored(tr.storedMarks ?? $cursor.marks())) tr.addStoredMark(mark);
            } else if (value !== null) {
                tr.addMark(from, to, mark);
            } else {
                tr.doc.nodesBetween(from, to, (run, pos) => {
                    if (run.isText && colored(run.marks)) {
                        tr.addMark(Math.max(from, pos), Math.min(to, pos + run.nodeSize), mark);
                    }
                });
            }
            continue;
        }
        const mark = value == null ? null : type.create({ value });
        if ($cursor) {
            tr.removeStoredMark(type);
            if (mark) tr.addStoredMark(mark);
        } else {
            tr.removeMark(from, to, type);
            if (mark) tr.addMark(from, to, mark);
        }
    }
}

export function formatCommand(changes) {
    return (state, dispatch) => {
        if (!editing.canEdit || protectedFormattingTarget(state)) return true;
        const tr = state.tr;
        applyTextFormatting(tr, changes);
        if (dispatch && (tr.docChanged || tr.storedMarksSet)) {
            dispatch(Object.hasOwn(changes, 'highlight') || Object.hasOwn(changes, 'verticalAlign') ? closeHistory(tr) : tr);
        }
        return true;
    };
}

const clearTextFormatting = Object.fromEntries(formatting.map(name => [name, null]));
export const clearDirectFormatting = formatCommand(clearTextFormatting);

export function clearFormatting(state, dispatch) {
    if (!editing.canEdit || protectedFormattingTarget(state)) return;
    const blocks = editableSelection(state);
    if (!blocks.length) return;

    const { $cursor, from, to } = state.selection;
    const tr = state.tr;
    applyTextFormatting(tr, clearTextFormatting, $cursor?.start() ?? from, $cursor?.end() ?? to);
    // A partial text selection leaves the enclosing paragraph's style intact.
    for (const { block, pos } of blocks) {
        if (block.attrs.style !== 'normal' && ($cursor || (from <= pos + 1 && to >= pos + block.nodeSize - 1))) {
            let { layout } = block.attrs;
            // Its imported typography belongs to the old style. Keep the paragraph geometry.
            if (layout?.paragraph) {
                const paragraph = { ...layout.paragraph, font: null, size: null, color: null, bold: false, italic: false };
                layout = { ...layout, paragraph };
            }
            tr.setNodeMarkup(pos, null, { ...block.attrs, style: 'normal', layout });
        }
    }
    if (!tr.docChanged && $cursor && state.storedMarks) applyTextFormatting(tr, clearTextFormatting);
    if (tr.docChanged || tr.storedMarksSet) dispatch(closeHistory(tr));
}

export function markCommand(name) {
    const command = toggleMark(schema.marks[name], null, { removeWhenPresent: false });
    return (state, dispatch) => {
        if (!editing.canEdit || touchesProtected(state.doc, state.selection.from, state.selection.to)) return true;
        return command(state, dispatch);
    };
}

export function toggleScript(value) {
    const { state } = view;
    if (writeBlocked() || view.composing) return;
    const current = activeValue(state, schema.marks.verticalAlign);
    formatCommand({ verticalAlign: current === value ? null : value })(state, view.dispatch);
}

export function editableSelection(state) {
    const { from, to, empty, $from } = state.selection;
    const blocks = [];
    if (empty && $from.parent.isTextblock) return [{ block: $from.parent, pos: $from.before() }];
    state.doc.nodesBetween(from, to, (block, pos) => {
        if (block.isTextblock && from < pos + block.nodeSize - 1 && to > pos + 1) blocks.push({ block, pos });
        return false;
    });
    return blocks;
}

export function changeParagraph(attribute, value) {
    if (!editing.canEdit || !view) return;
    const spacing = attribute === 'lineSpacing';
    if (spacing) {
        editParagraphLayout(attrs => attrs.settingLocks & settingLocks.line ? attrs
            : { ...attrs, lineSpacing: value, lineRule: null, lineTwips: null });
        return;
    }
    const { state } = view;
    const tr = state.tr;
    for (const { block, pos } of editableSelection(state)) {
        if (block.attrs[attribute] !== value) {
            const previous = block.attrs.layout;
            const layout = attribute !== 'style' ? previous : previous?.bookmark == null ? null
                : { bookmark: previous.bookmark, reference: previous.reference };
            tr.setNodeMarkup(pos, null, { ...block.attrs, [attribute]: value, layout });
        }
    }
    if (tr.docChanged) {
        if (state.storedMarks) tr.ensureMarks(state.storedMarks);
        view.dispatch(tr);
    }
}

export function editParagraphLayout(update) {
    const { state } = view;
    if (!editing.canEdit || writeBlocked() || view.composing || protectedFormattingTarget(state)) return;
    const tr = state.tr;
    for (const { block, pos } of editableSelection(state)) {
        const attrs = update(block.attrs);
        if (!sameParagraphSettings(attrs.settings, block.attrs.settings) || !sameSpacing(attrs, block.attrs)) {
            tr.setNodeMarkup(pos, null, attrs);
        }
    }
    if (!tr.docChanged) return;
    if (state.storedMarks) tr.ensureMarks(state.storedMarks);
    view.dispatch(closeHistory(tr));
    view.dispatch(closeHistory(view.state.tr));
}

export function adjustParagraphIndent(direction) {
    editParagraphLayout(attrs => {
        if (attrs.settingLocks & settingLocks.leftTwips) return attrs;
        const current = paragraphGeometry(attrs)?.left ?? 0;
        if (direction < 0 && current <= 0 || direction > 0 && current === maxTwips / 20) return attrs;
        const next = direction < 0 ? Math.max(0, Math.round(current * 20) - 360)
            : Math.min(maxTwips, Math.round(current * 20) + 360);
        return { ...attrs, settings: { ...attrs.settings, leftTwips: next } };
    });
}

export function listCommand(list) {
    return (state, dispatch) => {
        const { from, to } = state.selection;
        if (!editing.canEdit || touchesProtected(state.doc, from, to)) return true;
        const blocks = editableSelection(state);
        const value = blocks.every(({ block }) => block.attrs.list === list) ? null : list;
        const tr = state.tr;
        for (const { block, pos } of blocks) {
            if (block.attrs.list !== value) tr.setNodeMarkup(pos, null, { ...block.attrs, list: value });
        }
        if (dispatch && tr.docChanged) {
            if (state.storedMarks) tr.ensureMarks(state.storedMarks);
            dispatch(tr);
        }
        return true;
    };
}

export function activeMark(state, mark) {
    const { empty, $from, from, to } = state.selection;
    if (empty) return String(Boolean(mark.isInSet(state.storedMarks ?? $from.marks())));
    let marked = false;
    let unmarked = false;
    state.doc.nodesBetween(from, to, node => {
        if (node.isText) {
            if (mark.isInSet(node.marks)) marked = true;
            else unmarked = true;
        }
    });
    return marked && unmarked ? 'mixed' : String(marked);
}

export const mixedValue = Symbol('mixed');
export function activeValue(state, mark, defaultValue = null) {
    const { empty, $from, from, to } = state.selection;
    const valueOf = marks => mark.isInSet(marks)?.attrs.value ?? defaultValue;
    if (empty) return valueOf(state.storedMarks ?? $from.marks());
    let value;
    let mixed = false;
    state.doc.nodesBetween(from, to, node => {
        if (!node.isText || mixed) return;
        const current = valueOf(node.marks);
        if (value === undefined) value = current;
        else if (current !== value) mixed = true;
    });
    return mixed ? mixedValue : value ?? defaultValue;
}

// A native jump to the beginning just after focus can look like a browser
// selection reset to ProseMirror. Record the keyboard move in editor state.
export function documentEdge(atStart) {
    return (state, dispatch) => {
        const selection = atStart ? Selection.atStart(state.doc) : Selection.atEnd(state.doc);
        if (!(selection instanceof TextSelection)) return false;
        dispatch(state.tr.setSelection(selection).scrollIntoView());
        return true;
    };
}
