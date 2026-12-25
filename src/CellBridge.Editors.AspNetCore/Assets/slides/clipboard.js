import { canvas, duplicateObjectButton, objects, rail } from './dom.js';
import { mayAuthor, objectCommandBlocked } from './guards.js';
import { commandModifier, menuIcon } from './menus.js';
import { canCopyObject, copyUnavailable } from './shapes.js';
import { model, notesDrafts, saveState, selection, textDirty } from './state.js';
import { objectMessage } from './status.js';

export function createObjectClipboard({ pictures, runEdit }) {
    let copiedObject;
    let menuClipboardWrite;

    const objectClipboardType = 'application/x-cellbridge-slide-object';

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
            if (token ? token === copiedObject.token : event.clipboardData.getData('text/html')
                .includes(`data-cellbridge-slide-object="${copiedObject.token}"`)) {
                event.preventDefault();
                void pasteObject();
                return;
            }
            copiedObject = undefined;
            objectMessage('');
        }
        pictures.transferPicture(event, event.clipboardData);
    }

    function pasteMenuItem(run) {
        const stale = copiedObject && currentCopySource(copiedObject) < 0;
        const title = !copiedObject ? 'Copy an object from this presentation first.' : stale ? 'The presentation changed. Copy the object again.' :
            'Paste an object copied in this presentation.';
        return { label: 'Paste', icon: menuIcon('M9 5H5v16h14V5h-4M9 3h6v4H9zM9 12h6m-6 4h4'),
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

    document.addEventListener('cut', event => {
        if (!event.defaultPrevented && copiedObject) {
            copiedObject = undefined;
            objectMessage('');
        }
    });

    return {
        duplicateObject, copyObjectReason, copyObjectToClipboard, pasteCommand,
        pasteObject, focusedObjectTarget, pasteMenuItem, objectCopyMenuItems,
    };
}
