import { rangeForCells } from './cell-range.js';
import { byId, canvas, duplicateObjectButton, fields, notesField, notesPane, objects, rail } from './dom.js';
import { mayAuthor, objectCommandBlocked } from './guards.js';
import { commandModifier, menuIcon } from './menus.js';
import { canCopyObject, copyUnavailable } from './shapes.js';
import { drafts, interaction, model, notesDrafts, saveState, selection, textDirty } from './state.js';
import { objectMessage } from './status.js';
import { tableClipboardData } from './table-clipboard.js';

export function createObjectClipboard({ pictures, runEdit }) {
    let copiedObject;
    let menuClipboardWrite;
    let textTarget;
    let clipboardFocus;
    const cut = byId('cut');
    const copy = byId('copy');
    const copyTable = byId('copy-table');
    const paste = byId('paste');

    const objectClipboardType = 'application/x-cellbridge-slide-object';

    function currentField() {
        if (textTarget?.isConnected && (textTarget === fields.get(selection.paragraph) ||
            textTarget === drafts.cell?.field || textTarget === notesField.element && !notesPane.hidden)) return textTarget;
    }

    function canChange(field) {
        return mayAuthor() && !field.readOnly && !field.disabled && !interaction.composingField &&
            !drafts.cell?.composing && notesField.compositionSlide == null;
    }

    function updateClipboard() {
        if (!model.deck) return;
        const field = currentField();
        const selected = field && field.selectionStart !== field.selectionEnd;
        const clipboard = navigator.clipboard;
        const canWrite = Boolean(clipboard?.writeText);
        const shape = selection.shape;
        const tableReason = shape?.table ? tableCopyReason(shape) : '';
        const objectReason = !field && (shape?.table ? tableReason : copyObjectReason(shape));
        copy.disabled = field ? !selected || !canWrite : Boolean(objectReason);
        copy.title = field ? !canWrite ? 'Use the keyboard shortcut to copy text.' : 'Copy selected text' :
            objectReason || (shape?.table ? (copyWholeTable(clipboardFocus) ? 'Copy table' : 'Copy selected cells') :
                'Copy the selected object within this presentation');
        copyTable.disabled = !shape?.table || Boolean(tableReason);
        copyTable.title = tableReason || 'Copy the whole table';
        cut.disabled = !selected || !canWrite || !canChange(field);
        cut.title = canWrite ? 'Cut selected text' : 'Use the keyboard shortcut to cut text.';
        if (field) {
            paste.disabled = !canChange(field) || !clipboard?.readText;
            paste.title = clipboard?.readText ? 'Paste text' : 'Use the keyboard shortcut to paste text.';
        } else if (clipboard?.read) {
            paste.disabled = !mayAuthor() || !model.deck.slides[model.index];
            paste.title = 'Paste a copied object or a PNG or JPEG picture';
        } else {
            const reason = pasteObjectReason(currentCopySource(copiedObject));
            paste.disabled = Boolean(reason);
            paste.title = reason || 'Paste the object copied in this presentation';
        }
    }

    function matchesObject(copy, token, html) {
        return token ? token === copy.token : html.includes(`data-cellbridge-slide-object="${copy.token}"`);
    }

    async function pasteGraphic(slide) {
        // Browsers without clipboard reads still support the presentation's local copy.
        if (!navigator.clipboard?.read) return pasteObject();
        const copy = copiedObject;
        const items = await navigator.clipboard.read();
        const marker = copy && items.find(item => item.types.includes(objectClipboardType) || item.types.includes('text/html'));
        const type = marker?.types.includes(objectClipboardType) ? objectClipboardType : 'text/html';
        const value = marker && await (await marker.getType(type)).text();
        if (copy !== copiedObject || currentField() || model.deck.slides[model.index] !== slide) return;
        if (marker && matchesObject(copy, type === objectClipboardType ? value : '', value)) return pasteObject();
        copiedObject = undefined;
        const picture = items.find(item => item.types.some(type => type === 'image/png' || type === 'image/jpeg'));
        if (!picture) return objectMessage('Copy a PNG or JPEG, or select a text box to paste text.', true);
        const blob = await picture.getType(picture.types.includes('image/png') ? 'image/png' : 'image/jpeg');
        if (!currentField()) return pictures.insertImage(blob, slide);
    }

    async function editClipboard(action) {
        updateClipboard();
        if (action.disabled) return;
        const field = currentField();
        const slide = model.deck.slides[model.index];
        if (!field && action === copy) {
            const shape = selection.shape;
            return shape?.table ? copyTableToClipboard(shape, copyWholeTable(clipboardFocus)) : copyObjectToClipboard(shape);
        }
        try {
            if (!field) return await pasteGraphic(slide);
            const { selectionStart: start, selectionEnd: end, value } = field;
            let text = '';
            if (action === paste) text = (await navigator.clipboard.readText()).replace(/\r\n?/g, '\n');
            else {
                await navigator.clipboard.writeText(value.slice(start, end));
                copiedObject = undefined;
                if (action === copy) return;
            }
            // Permission prompts can outlive the selection or the current slide.
            if (currentField() !== field || !canChange(field) || field.value !== value ||
                field.selectionStart !== start || field.selectionEnd !== end || model.deck.slides[model.index] !== slide) return;
            if (action === paste && !text) return;
            if (value.length - (end - start) + text.length > field.maxLength)
                return objectMessage('The pasted text would exceed the text limit.', true);
            field.focus({ preventScroll: true });
            const inputType = action === cut ? 'deleteByCut' : 'insertFromPaste';
            const init = { bubbles: true, inputType, data: text };
            if (!field.dispatchEvent(new InputEvent('beforeinput', { ...init, cancelable: true }))) return;
            field.setRangeText(text, start, end, 'end');
            field.dispatchEvent(new InputEvent('input', init));
            objectMessage('');
        } catch {
            objectMessage(!field && copiedObject
                ? 'Clipboard access is unavailable. Use Paste object on the slide menu for the local copy.'
                : 'Clipboard access is unavailable. Use the keyboard shortcut instead.', true);
        } finally {
            updateClipboard();
        }
    }

    function clipboardBlocked() {
        return objectCommandBlocked() || (saveState.savingText || saveState.savingNotes || textDirty() || notesDrafts.size
            ? 'Save pending edits, then copy the object again.' : '');
    }

    function duplicateObject(shape) {
        const reason = objectCommandBlocked() || (shape !== selection.shape || !objects.has(shape) || !canCopyObject(shape) ? copyUnavailable : '');
        if (reason) return objectMessage(reason, true);
        objectMessage('');
        void runEdit({ kind: 'copyObject', shape: shape.id });
    }

    function uniqueSlideNumber(id) {
        if (!Number.isInteger(id) || id <= 0) return -1;
        const slides = model.deck.slides;
        const number = slides.findIndex(slide => slide.slideId === id);
        return number === slides.findLastIndex(slide => slide.slideId === id) ? number : -1;
    }

    function currentCopySource(copy) {
        if (!copy || copy.version !== model.version) return -1;
        const slide = uniqueSlideNumber(copy.slideId);
        const shapes = model.deck.slides[slide]?.shapes.filter(shape => shape.id === copy.shape);
        return shapes?.length === 1 && canCopyObject(shapes[0]) ? slide : -1;
    }

    function copyObjectReason(shape) {
        return clipboardBlocked() || (shape !== selection.shape || !canCopyObject(shape) || !objects.has(shape) ? copyUnavailable : '') ||
            (uniqueSlideNumber(model.deck.slides[model.index]?.slideId) !== model.index ? 'This slide has no unique object clipboard address.' : '');
    }

    function tableCopyReason(shape) {
        return model.presenting || !shape?.table || shape !== selection.shape || !objects.has(shape)
            ? 'Select a table or a range of cells to copy.' :
            drafts.cell ? 'Save the cell text before copying the table.' : '';
    }

    function copyWholeTable(target) {
        return !selection.cell || Boolean(target && focusedObjectTarget(target));
    }

    function createObjectCopy(shape) {
        return { version: model.version, slideId: model.deck.slides[model.index].slideId, shape: shape.id,
            token: crypto.getRandomValues(new Uint32Array(4)).join('-') };
    }

    async function copyTableToClipboard(shape, whole, clipboard) {
        const reason = tableCopyReason(shape);
        if (reason) return objectMessage(reason, true);
        const { table } = shape;
        const range = !whole && rangeForCells() || { row: 0, column: 0, rows: table.rows.length, columns: table.columns.length };
        const full = range.rows === table.rows.length && range.columns === table.columns.length;
        const copy = full && !copyObjectReason(shape) ? createObjectCopy(shape) : undefined;
        copiedObject = copy;
        const edit = saveState.authoring?.edit;
        const pendingFill = edit?.kind === 'tableFill' && edit.slide === model.index && edit.shape === shape.id ? edit : undefined;
        const payload = { ...tableClipboardData(table, range, pendingFill), copy };
        try {
            let wroteHtml = true;
            if (clipboard) writeClipboard(clipboard, payload);
            else if (!writeMenuClipboard(payload)) wroteHtml = await writeSystemTable(payload);
            objectMessage(copy ? (wroteHtml ? 'Table copied. Paste on a slide to keep it editable.' :
                'Table text copied. Use Paste object on the slide menu to keep the table editable.') :
                full ? 'Table copied as cells.' : 'Selected cells copied.');
        } catch {
            objectMessage(copy ? 'System clipboard access is unavailable. Use Paste object on the slide menu for the editable table.' :
                'Clipboard access is unavailable. Use the keyboard shortcut to copy cells.', true);
        } finally {
            updateClipboard();
        }
    }

    async function writeSystemTable({ html, text, copy }) {
        if (navigator.clipboard?.write && typeof ClipboardItem !== 'undefined') {
            try {
                await navigator.clipboard.write([new ClipboardItem({
                    'text/html': new Blob([clipboardHtml(html, copy)], { type: 'text/html' }),
                    'text/plain': new Blob([text], { type: 'text/plain' }),
                })]);
                return true;
            } catch {
                // Plain text remains useful in browsers that reject HTML clipboard writes.
            }
        }
        await navigator.clipboard.writeText(text);
        return false;
    }

    function copyObjectToClipboard(shape, clipboard) {
        if (shape?.table) return copyTableToClipboard(shape, true, clipboard);
        const reason = copyObjectReason(shape);
        if (reason) {
            copiedObject = undefined;
            updateClipboard();
            objectMessage(reason, true);
            return false;
        }
        copiedObject = createObjectCopy(shape);
        if (clipboard) writeClipboard(clipboard, { copy: copiedObject });
        else writeMenuClipboard({ copy: copiedObject });
        objectMessage('Object copied. Choose a slide and use Paste.');
        updateClipboard();
        return true;
    }

    function writeMenuClipboard(payload) {
        // The menu and toolbar can use the same event as the platform Copy shortcut.
        menuClipboardWrite = payload;
        try {
            document.execCommand?.('copy');
            return menuClipboardWrite === undefined;
        } catch {
            return false;
        } finally {
            menuClipboardWrite = undefined;
        }
    }

    function clipboardHtml(html, copy) {
        // Some browsers preserve only standard clipboard types.
        return (copy ? `<span data-cellbridge-slide-object="${copy.token}"></span>` : '') + html;
    }

    function writeClipboard(clipboard, { copy, html = '', text }) {
        if (copy) clipboard.setData(objectClipboardType, copy.token);
        clipboard.setData('text/html', clipboardHtml(html, copy));
        if (text !== undefined) clipboard.setData('text/plain', text);
    }

    function pasteObjectReason(slide) {
        return clipboardBlocked() || (!copiedObject ? 'Copy an object from this presentation first.' :
            slide < 0 ? 'The presentation changed. Copy the object again.' :
                uniqueSlideNumber(model.deck.slides[model.index]?.slideId) !== model.index ? 'Choose a destination slide with a unique ID.' : '');
    }

    function pasteCommand(slide) {
        if (!copiedObject) return;
        const reason = pasteObjectReason(currentCopySource(copiedObject));
        return {
            id: 'paste-object', label: 'Paste object', aliases: 'paste copied shape', icon: 'copy',
            shortcut: commandModifier + 'v', disabled: Boolean(reason), reason,
            run: () => { if (model.deck.slides[model.index] === slide) void pasteObject(); },
        };
    }

    async function pasteObject() {
        const slide = currentCopySource(copiedObject);
        const reason = pasteObjectReason(slide);
        if (reason) return objectMessage(reason, true);
        objectMessage('');
        const copy = copiedObject;
        const source = model.deck.slides[slide].shapes.find(shape => shape.id === copy.shape);
        if (await runEdit({ kind: 'copyObject', slide, shape: copy.shape, target: model.index })) {
            // Only our own acknowledged paste can extend the token to another revision.
            const original = model.deck.slides[slide]?.shapes.find(shape => shape.id === copy.shape);
            if (copiedObject === copy && model.deck.slides[slide]?.slideId === copy.slideId &&
                JSON.stringify(source) === JSON.stringify(original)) copy.version = model.version;
            updateClipboard();
            objectMessage('Object pasted.');
        }
    }

    function focusedObjectTarget(target) {
        if (!selection.shape) return;
        if (target === canvas || target === objects.get(selection.shape) ||
            selection.frame?.contains(target) && target.matches('.object-handle'))
            return selection.shape;
    }

    function clipboardTarget(event) {
        // Firefox dispatches on body. Chromium can dispatch at the collapsed
        // selection in a child paragraph even when its slide or cell has focus.
        const active = document.activeElement;
        if (event.target === document.body || (active === canvas || focusedObjectTarget(active) ||
            focusedTableCell(active)) && active.contains(event.target)) return active;
        return event.target;
    }

    function focusedTableCell(target) {
        if (target?.matches?.('td[data-row]') && objects.get(selection.shape)?.contains(target))
            return selection.shape;
    }

    function clipboardCopy(event) {
        if (event.defaultPrevented || !event.clipboardData) return;
        if (menuClipboardWrite) {
            writeClipboard(event.clipboardData, menuClipboardWrite);
            menuClipboardWrite = undefined;
            event.preventDefault();
            return;
        }
        const target = clipboardTarget(event);
        const shape = focusedObjectTarget(target) ?? focusedTableCell(target);
        if (!model.presenting && shape && !window.CellBridgeMenu?.isOpen && !document.querySelector('dialog[open]') &&
            document.getSelection()?.isCollapsed !== false) {
            if (shape.table) {
                if (tableCopyReason(shape)) return;
                event.preventDefault();
                void copyTableToClipboard(shape, copyWholeTable(target), event.clipboardData);
            } else if (copyObjectToClipboard(shape, event.clipboardData))
                event.preventDefault();
        } else if (copiedObject) {
            copiedObject = undefined;
            updateClipboard();
            objectMessage('');
        }
    }

    function clipboardPaste(event) {
        if (event.defaultPrevented || !event.clipboardData || !model.deck || model.presenting ||
            window.CellBridgeMenu?.isOpen || document.querySelector('dialog[open]') ||
            document.getSelection()?.isCollapsed === false) return;
        const target = clipboardTarget(event);
        const tableCell = focusedTableCell(target);
        if (target !== canvas && target !== rail.children[model.index] && !focusedObjectTarget(target) && !tableCell) return;
        if (copiedObject) {
            const token = event.clipboardData.getData(objectClipboardType);
            if (matchesObject(copiedObject, token, event.clipboardData.getData('text/html'))) {
                event.preventDefault();
                void pasteObject();
                return;
            }
            copiedObject = undefined;
            updateClipboard();
            objectMessage('');
        }
        if (!tableCell) pictures.transferPicture(event, event.clipboardData);
    }

    function pasteMenuItem(run) {
        const stale = copiedObject && currentCopySource(copiedObject) < 0;
        const title = !copiedObject ? 'Copy an object from this presentation first.' : stale ? 'The presentation changed. Copy the object again.' :
            'Paste an object copied in this presentation.';
        return { label: 'Paste object', icon: menuIcon('M9 5H5v16h14V5h-4M9 3h6v4H9zM9 12h6m-6 4h4'),
            shortcut: commandModifier + 'V', title, run, disabled: !mayAuthor() || !copiedObject || stale };
    }

    function objectCopyMenuItems(shape, onObject) {
        const editable = canCopyObject(shape);
        if (!editable && !shape.table) return [];
        const items = [];
        if (editable) items.push({ label: 'Duplicate object', icon: duplicateObjectButton.querySelector('svg'),
            shortcut: commandModifier + 'D', title: 'Duplicate this object.',
            run: onObject(() => duplicateObject(shape)) });
        items.push(
            { label: shape.table ? 'Copy table' : 'Copy', icon: menuIcon('M8 8h13v13H8zM5 16H3V3h13v2'),
                shortcut: shape.table ? undefined : commandModifier + 'C',
                title: shape.table ? 'Copy the whole table.' : 'Copy this object within the presentation.',
                run: onObject(() => copyObjectToClipboard(shape)) },
            pasteMenuItem(onObject(pasteObject)));
        return items;
    }

    function cellCopyMenuItem(shape, onObject) {
        return { label: 'Copy cells', icon: menuIcon('M8 8h13v13H8zM5 16H3V3h13v2'), shortcut: commandModifier + 'C',
            run: onObject(() => copyTableToClipboard(shape, false)) };
    }

    document.addEventListener('copy', clipboardCopy);
    document.addEventListener('paste', clipboardPaste);
    for (const action of [cut, copy, paste]) {
        action.addEventListener('mousedown', event => {
            if (event.button === 0 && currentField()) event.preventDefault();
        });
        action.addEventListener('click', () => void editClipboard(action));
    }
    copyTable.addEventListener('click', () => void copyTableToClipboard(selection.shape, true));
    document.addEventListener('focusin', event => {
        if (event.target.closest('.editor-toolbar, .editor-command-panel, .editor-command-trigger')) return;
        clipboardFocus = event.target;
        textTarget = event.target instanceof HTMLTextAreaElement ? event.target : undefined;
        updateClipboard();
    });
    document.addEventListener('selectionchange', updateClipboard);
    document.addEventListener('select', updateClipboard);

    document.addEventListener('cut', event => {
        if (!event.defaultPrevented && copiedObject) {
            copiedObject = undefined;
            updateClipboard();
            objectMessage('');
        }
    });

    return {
        duplicateObject, copyObjectReason, copyObjectToClipboard, pasteCommand, updateClipboard,
        pasteObject, focusedObjectTarget, pasteMenuItem, objectCopyMenuItems, cellCopyMenuItem,
    };
}
