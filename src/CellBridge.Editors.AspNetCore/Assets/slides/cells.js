import { selectedCellElement, tableEdit } from './cell-range.js';
import { objects, tableEditCell, tableTools, tableToolsButton } from './dom.js';
import { cellDraftDirty } from './drafts.js';
import { layoutAlignment, layoutCharacters } from './drawing.js';
import { canOpenSlidePanel, mayAuthor } from './guards.js';
import { cellTextFormat } from './paragraphs.js';
import { session } from './session.js';
import { drafts, model, selection } from './state.js';
import { updateDraftWarning } from './status.js';

export function createCellEditor({ runEdit, selectObject, tables }) {
    function adjacentCell(td, backward) {
        // Only merged anchors have a td, in logical row and column order.
        const cells = [...td.closest('table').querySelectorAll('td[data-row]')];
        return cells[cells.indexOf(td) + (backward ? -1 : 1)];
    }

    function focusCell(td) {
        tables.selectCell(Number(td.dataset.row), Number(td.dataset.column));
        td.focus({ preventScroll: true });
    }

    function selectedCellWord(td) {
        const textSelectionRange = document.getSelection();
        if (!textSelectionRange?.rangeCount || textSelectionRange.isCollapsed) return;
        const word = textSelectionRange.getRangeAt(0);
        const text = td.firstElementChild;
        if (!text.contains(word.commonAncestorContainer)) return;
        // The rendered runs include the same line breaks and UTF-16 offsets as the textarea.
        const prefix = document.createRange();
        prefix.selectNodeContents(text);
        prefix.setEnd(word.startContainer, word.startOffset);
        const start = prefix.toString().length;
        return [start, start + word.toString().length];
    }

    function openCellEditor(replacement, textSelectionRange) {
        const td = selectedCellElement();
        if (!mayAuthor() || !td || !selection.shape.table?.canEdit || !canOpenSlidePanel()) return;
        if (!tableTools.hidden) tableToolsButton.click();
        const { row, column } = selection.cell;
        const field = document.createElement('textarea');
        field.id = 'cell-text';
        field.rows = 1;
        field.maxLength = 32767;
        field.setAttribute('aria-label', `Cell text, row ${row + 1}, column ${column + 1}`);
        field.setAttribute('aria-describedby', 'cell-edit-hint');
        const format = cellTextFormat(selection.shape, selection.cell);
        layoutCharacters(field, format);
        layoutAlignment(field, format.align);
        field.value = selection.cell.text;
        const draft = drafts.cell = {
            td, field, initial: field.value, slide: model.deck.slides[model.index], shape: selection.shape,
            command: tableEdit('tableText', { slide: model.index, row, column }), saving: false,
        };
        td.firstElementChild.hidden = true;
        td.append(field);
        field.addEventListener('input', updateDraftWarning);
        field.addEventListener('focus', () => {
            if (selectedCellElement() !== td && drafts.cell === draft) {
                selectObject(draft.shape);
                tables.selectCell(row, column);
            }
        });
        field.addEventListener('compositionstart', () => { draft.composing = true; });
        field.addEventListener('compositionend', () => {
            draft.composing = false;
            if (document.activeElement !== field) queueMicrotask(() => commitCellEditor(draft));
        });
        field.addEventListener('blur', () => {
            if (field.value !== draft.submitted) void commitCellEditor(draft);
        });
        field.addEventListener('keydown', event => {
            // Keep native text selection and undo inside the field.
            if (event.altKey) return;
            event.stopPropagation();
            if (event.isComposing || draft.composing || event.keyCode === 229 || draft.saving) return;
            const shortcut = event.ctrlKey || event.metaKey;
            if (shortcut && event.key.toLowerCase() !== 's') return;
            if (event.key === 'Escape') {
                event.preventDefault();
                closeCellEditor(draft, true);
            } else if (shortcut || event.key === 'Enter' && !event.shiftKey || event.key === 'Tab') {
                const direction = event.key === 'Tab' ? (event.shiftKey ? -1 : 1) : 0;
                if (direction && !adjacentCell(td, direction < 0)) return;
                event.preventDefault();
                if (shortcut && !cellDraftDirty()) void session.flush({ explicit: true });
                else void commitCellEditor(draft, true, direction);
            }
        });
        field.focus({ preventScroll: true });
        if (replacement !== undefined) {
            field.setRangeText(replacement, 0, field.value.length, 'end');
            updateDraftWarning();
        } else if (textSelectionRange) field.setSelectionRange(...textSelectionRange);
        else field.setSelectionRange(field.value.length, field.value.length);
    }

    function closeCellEditor(draft, restoreFocus) {
        if (drafts.cell !== draft) return;
        drafts.cell = undefined;
        draft.field.remove();
        draft.td.firstElementChild.hidden = false;
        updateDraftWarning();
        if (restoreFocus && draft.td.isConnected) {
            selectObject(draft.shape);
            focusCell(draft.td);
        }
    }

    async function commitCellEditor(draft, restoreFocus = false, direction = 0) {
        if (drafts.cell !== draft || draft.saving || draft.composing) return;
        const { field, command, slide, shape, td } = draft;
        if (cellDraftDirty()) {
            // Blur can run after a new cell has already been selected. Save to the original anchor.
            if (!mayAuthor() || slide !== model.deck.slides[command.slide] || !shape.table.canEdit ||
                !objects.get(shape)?.contains(td) || !td.contains(field)) return;
            draft.saving = field.readOnly = true;
            draft.leaving = !restoreFocus;
            draft.submitted = field.value;
            const saved = await runEdit({ ...command, text: field.value });
            if (drafts.cell !== draft) return;
            if (!saved && field.isConnected) {
                draft.saving = draft.leaving = false;
                field.readOnly = !mayAuthor();
                return;
            }
        }
        closeCellEditor(draft, restoreFocus);
        const current = selectedCellElement();
        if (!direction || !current || document.activeElement !== current || selection.shape.id !== shape.id ||
            selection.cell.row !== command.row || selection.cell.column !== command.column) return;
        const next = adjacentCell(current, direction < 0);
        if (next) {
            focusCell(next);
            openCellEditor();
            drafts.cell?.field.select();
        }
    }

    tableEditCell.addEventListener('click', () => openCellEditor());

    return { adjacentCell, focusCell, selectedCellWord, openCellEditor, closeCellEditor, commitCellEditor };
}
