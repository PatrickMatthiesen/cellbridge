import { byId, canvas, duplicateObjectButton, fields, notesField, notesPane, objects, rail } from './dom.js';
import { mayAuthor, objectCommandBlocked } from './guards.js';
import { commandModifier, menuIcon } from './menus.js';
import { canCopyObject, copyUnavailable } from './shapes.js';
import { drafts, interaction, model, notesDrafts, saveState, selection, textDirty } from './state.js';
import { objectMessage } from './status.js';

export function createObjectClipboard({ pictures, runEdit }) {
    let copiedObject;
    let menuClipboardWrite;
    let textTarget;
    const cut = byId('cut');
    const copy = byId('copy');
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
        const objectReason = !field && copyObjectReason(selection.shape);
        copy.disabled = field ? !selected || !canWrite : Boolean(objectReason);
        copy.title = field ? !canWrite ? 'Use the keyboard shortcut to copy text.' : 'Copy selected text' :
            objectReason || 'Copy the selected object within this presentation';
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
        if (!field && action === copy) return copyObjectToClipboard(selection.shape);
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

    function copyObjectToClipboard(shape, clipboard) {
        const slide = model.deck.slides[model.index];
        const reason = copyObjectReason(shape);
        if (reason) {
            copiedObject = undefined;
            updateClipboard();
            objectMessage(reason, true);
            return false;
        }
        copiedObject = { version: model.version, slideId: slide.slideId, shape: shape.id,
            token: crypto.getRandomValues(new Uint32Array(4)).join('-') };
        if (clipboard) writeObjectClipboard(clipboard, copiedObject);
        else {
            // A menu click can write the same clipboard marker as the native Copy shortcut.
            menuClipboardWrite = copiedObject;
            try { document.execCommand?.('copy'); }
            catch { /* The in-presentation Paste command can still use the local copy. */ }
            finally { menuClipboardWrite = undefined; }
        }
        objectMessage('Object copied. Choose a slide and use Paste.');
        updateClipboard();
        return true;
    }

    function writeObjectClipboard(clipboard, copy) {
        clipboard.setData(objectClipboardType, copy.token);
        // Some browsers preserve only standard clipboard types. This marker carries no deck data.
        clipboard.setData('text/html', `<span data-cellbridge-slide-object="${copy.token}"></span>`);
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
        // Firefox can dispatch on body when a non-editable slide control owns focus.
        return event.target === document.body ? document.activeElement : event.target;
    }

    function clipboardCopy(event) {
        if (event.defaultPrevented || !event.clipboardData) return;
        if (menuClipboardWrite) {
            writeObjectClipboard(event.clipboardData, menuClipboardWrite);
            event.preventDefault();
            return;
        }
        const shape = focusedObjectTarget(clipboardTarget(event));
        if (!model.presenting && shape && !window.CellBridgeMenu?.isOpen && !document.querySelector('dialog[open]') &&
            document.getSelection()?.isCollapsed !== false) {
            if (copyObjectToClipboard(shape, event.clipboardData))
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
        if (target !== canvas && target !== rail.children[model.index] && !focusedObjectTarget(target)) return;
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
        pictures.transferPicture(event, event.clipboardData);
    }

    function pasteMenuItem(run) {
        const stale = copiedObject && currentCopySource(copiedObject) < 0;
        const title = !copiedObject ? 'Copy an object from this presentation first.' : stale ? 'The presentation changed. Copy the object again.' :
            'Paste an object copied in this presentation.';
        return { label: 'Paste object', icon: menuIcon('M9 5H5v16h14V5h-4M9 3h6v4H9zM9 12h6m-6 4h4'),
            shortcut: commandModifier + 'V', title, run, disabled: !mayAuthor() || !copiedObject || stale };
    }

    function objectCopyMenuItems(shape, onObject) {
        if (!canCopyObject(shape)) return [];
        return [
            { label: 'Duplicate object', icon: duplicateObjectButton.querySelector('svg'), shortcut: commandModifier + 'D',
                title: 'Duplicate this object.',
                run: onObject(() => duplicateObject(shape)) },
            { label: 'Copy', icon: menuIcon('M8 8h13v13H8zM5 16H3V3h13v2'), shortcut: commandModifier + 'C',
                title: 'Copy this object within the presentation.',
                run: onObject(() => copyObjectToClipboard(shape)) },
            pasteMenuItem(onObject(pasteObject)),
        ];
    }

    document.addEventListener('copy', clipboardCopy);
    document.addEventListener('paste', clipboardPaste);
    for (const action of [cut, copy, paste]) {
        action.addEventListener('mousedown', event => {
            if (event.button === 0 && currentField()) event.preventDefault();
        });
        action.addEventListener('click', () => void editClipboard(action));
    }
    document.addEventListener('focusin', event => {
        if (event.target.closest('.editor-toolbar, .editor-command-panel, .editor-command-trigger')) return;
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
        pasteObject, focusedObjectTarget, pasteMenuItem, objectCopyMenuItems,
    };
}
