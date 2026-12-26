import { closeHistory, TextSelection } from '../../word-engine.js';
import { atTextareaLineBoundary } from '../../word-tables.js';
import { cellWritable, drafts, editing, writeBlocked } from '../access.js';
import { authoring, byId, cellEdit, controls } from '../controls.js';
import { schema } from '../document/schema.js';
import { allocateKey } from '../document/serialization.js';
import { reviewBlock } from '../document/sources.js';
import { updateObjectControls } from '../objects/controls.js';
import {
    applyCellText, closeObjectEdit, focusPastTable, openObjectEdit, openTableAtEdge, submitObjectEdit,
    tableParagraphs, tableTextSelector,
} from '../objects/editor.js';
import { objectChanged } from '../objects/values.js';
import { showNotice } from '../save/notice.js';
import { historyShortcut } from '../save/undo.js';
import { view } from '../session.js';
import { resizeCellEditor } from '../viewport.js';
import { focusCellEditor, toggleCellMark } from './cells.js';
import {
    authoringCell, canAppendRow, clearTableCell, selectedTableCell, updateAuthoringToolbar,
} from './selection.js';

function nextTableParagraph(trigger, backward, byCell = false) {
    const targets = tableParagraphs(trigger.closest('.word-table-wrap'));
    const index = targets.indexOf(trigger);
    if (index < 0) return;
    const step = backward ? -1 : 1;
    let next = index + step;
    if (byCell) {
        const cell = target => target?.closest('td, th');
        const current = cell(trigger);
        while (cell(targets[next]) === current) next += step;
        const destination = cell(targets[next]);
        while (backward && destination && cell(targets[next - 1]) === destination) next--;
    }
    return targets[next];
}

async function appendTableRow(pending) {
    if (objectChanged()) {
        // Text and row insertion are separate commits. Reopen the saved cell
        // so retrying a failed insertion never resubmits the text.
        const { table } = pending.layout;
        await submitObjectEdit({ tableParagraph: pending.tableParagraph });
        if (drafts.object === pending) return; // The text save failed.
        if (!canAppendRow(drafts.object) || drafts.object.layout.table.rows.length !== table.rows.length ||
            drafts.object.layout.table.columns.length !== table.columns.length) {
            showNotice('Table text saved. Check the table layout before inserting a row.');
            return;
        }
    }
    await submitObjectEdit({ appendRow: true });
}

export function tableArrowDirection(event) {
    if (event.defaultPrevented || event.isComposing || event.keyCode === 229 ||
        event.shiftKey || event.altKey || event.ctrlKey || event.metaKey) return null;
    return event.key === 'ArrowUp' ? 'up' : event.key === 'ArrowDown' ? 'down' : null;
}

export function addTableParagraph(node, direction) {
    if (!editing.canEdit || writeBlocked() || drafts.object || view.composing) return false;
    const table = reviewBlock(node.attrs.key);
    if (!table?.block.attrs.layout?.table) return false;
    const pos = direction === 'up' ? table.pos : table.pos + table.block.nodeSize;
    const tr = view.state.tr.insert(pos, schema.nodes.paragraph.create({ key: allocateKey() }));
    tr.setSelection(TextSelection.create(tr.doc, pos + 1));
    view.dispatch(closeHistory(tr).scrollIntoView());
    view.focus();
    return true;
}

export function handleProtectedTableKey(node, dom, event) {
    const edge = event.target.dataset.tableEdge;
    if (edge && event.key === 'Enter' && !event.repeat && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey)
        return addTableParagraph(node, edge);
    const direction = tableArrowDirection(event);
    if (!direction || !editing.canEdit || writeBlocked() || view.composing || document.getSelection()?.isCollapsed === false) return false;
    if (event.target === dom || edge) {
        return edge !== direction && openTableAtEdge(node, dom, direction);
    }
    if (authoringCell(event.target) === event.target) return openTableAtEdge(node, event.target, direction);
    const trigger = event.target.closest(tableTextSelector);
    if (!trigger) return false;
    const target = nextTableParagraph(trigger, direction === 'up');
    if (target) {
        openObjectEdit(node, target, { direction });
        return drafts.object?.trigger === target;
    }
    const block = reviewBlock(node.attrs.key);
    if (!block) return false;
    focusPastTable(block.block, block.pos, dom, direction);
    return true;
}

function atCellLineBoundary(rich, direction) {
    const backward = direction === 'up';
    if (!rich) return atTextareaLineBoundary(cellEdit.input, backward);
    const { $cursor } = rich.state.selection;
    if (!$cursor) return false;
    const text = $cursor.parent.textContent;
    const between = backward ? text.slice(0, $cursor.parentOffset) : text.slice($cursor.parentOffset);
    return !between.includes('\n') && rich.endOfTextblock(direction);
}

export function bindTableNavigation() {
    // Handle cell navigation before ProseMirror consumes Enter or Escape.
    cellEdit.form.addEventListener('keydown', event => {
        if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return;
        const pending = drafts.object;
        if (pending?.kind !== 'text' || pending.rich?.composing) return;
        const { rich } = pending;
        const inText = rich ? rich.dom.contains(event.target) : event.target === cellEdit.input;
        if (event.ctrlKey || event.metaKey) {
            if (!rich || !inText || event.altKey) return;
            const key = event.key.toLowerCase();
            const mark = event.shiftKey ? key === 'x' && 'strike' : { b: 'bold', i: 'italic', u: 'underline' }[key];
            if (mark) {
                event.preventDefault();
                if (!event.repeat) toggleCellMark(mark);
            } else if (key === 'a' && !event.shiftKey) {
                event.preventDefault();
                const { doc, tr } = rich.state;
                rich.dispatch(tr.setSelection(TextSelection.create(doc, 1, doc.content.size - 1)));
            } else if (historyShortcut(event)) event.preventDefault();
            return;
        }
        if (event.altKey) {
            if (event.key === 'F10' && !event.shiftKey) {
                event.preventDefault();
                event.stopPropagation();
                const action = cellEdit.apply.disabled ? cellEdit.cancel : cellEdit.apply;
                if (!inText) focusCellEditor();
                else if (!action.disabled) action.focus({ preventScroll: true });
            }
            return;
        }
        if (event.key === 'Escape') {
            event.preventDefault();
            event.stopPropagation();
            if (!pending.saving) closeObjectEdit();
            return;
        }
        if (!inText) return;
        const direction = tableArrowDirection(event);
        if (event.key === 'Tab' || direction) {
            const backward = direction ? direction === 'up' : event.shiftKey;
            if (direction && !atCellLineBoundary(rich, direction)) return;
            const target = nextTableParagraph(pending.trigger, backward, !direction);
            if (!target && !direction) {
                if (backward || !canAppendRow(pending)) return;
                event.preventDefault();
                if (!event.repeat && !pending.saving) void appendTableRow(pending);
                return;
            }
            const destination = { direction, tableParagraph: target ? Number(target.dataset.tableParagraph) : null };
            event.preventDefault();
            if (pending.saving) return;
            if (objectChanged()) {
                if (cellEdit.apply.disabled) cellEdit.error.textContent ||= 'Copy or cancel this draft before leaving this edit.';
                else void submitObjectEdit(destination);
            } else closeObjectEdit(pending.key, { destination });
        } else if (event.key === 'Enter' && (!event.shiftKey || rich)) {
            event.preventDefault();
            if (!event.shiftKey) applyCellText();
            else if (cellWritable(pending)) rich.dispatch(rich.state.tr.insertText('\n').scrollIntoView());
        }
    }, true);
    cellEdit.form.addEventListener('submit', event => {
        event.preventDefault();
        void submitObjectEdit();
    });
    cellEdit.input.addEventListener('input', () => {
        cellEdit.error.textContent = '';
        resizeCellEditor(drafts.object);
        updateObjectControls();
    });
    cellEdit.cancel.addEventListener('click', () => {
        if (!drafts.object.saving) closeObjectEdit();
    });
    document.addEventListener('click', event => {
        if (drafts.object?.kind !== 'text') return;
        const button = event.target.closest('button');
        if (drafts.object.rich && (controls.marks.includes(button) || button === controls.undo || button === controls.redo)) return;
        if (cellEdit.form.contains(event.target) || controls.notice.contains(event.target) ||
            authoring.cellLayout.contains(event.target) || authoring.layout.contains(event.target) ||
            event.target.closest('.library-link, .editor-presence, [aria-controls="editor-recovery"], .editor-tab-bar, .editor-strip-scroll, #editor-ribbon-layout') ||
            byId('editor-recovery')?.open) return;
        if (!drafts.object.saving && !objectChanged()) {
            closeObjectEdit(undefined, { focus: false });
            return;
        }
        event.preventDefault();
        event.stopPropagation();
        if (drafts.object.saving) return;
        cellEdit.error.textContent ||= 'Apply or cancel your changes before leaving this edit.';
        focusCellEditor();
    }, true);
    controls.editor.addEventListener('click', event => {
        if (!selectedTableCell || drafts.object?.kind === 'text' || authoringCell(event.target)) return;
        clearTableCell();
        updateAuthoringToolbar();
    }, true);
    controls.editor.addEventListener('focusin', event => {
        if (!selectedTableCell || drafts.object?.kind === 'text' || authoringCell(event.target)) return;
        clearTableCell();
        updateAuthoringToolbar();
    }, true);
}
