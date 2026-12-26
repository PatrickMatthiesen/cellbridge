import { cellWritable, drafts, editing, objectEditsAvailable } from '../access.js';
import { controls, toolstrip } from '../controls.js';
import { protectedPreview } from '../document/selection.js';
import { objectCommands } from '../objects/menu.js';
import { objectChanged } from '../objects/values.js';
import { view } from '../session.js';
import { selectedTableCell } from '../tables/selection.js';

const buttons = [...toolstrip.querySelectorAll('[data-word-object]')];
let selectedObject;
let active;

// Keep the target while focus is in the ribbon or a dialog. Re-resolve the
// document node before every command, including after a coauthor refresh.
function currentCommands() {
    if (!view || !objectEditsAvailable()) return;
    if (selectedObject && !view.dom.contains(selectedObject)) selectedObject = null;
    const target = selectedObject ?? selectedTableCell?.cell;
    const preview = protectedPreview(target);
    if (!preview || target.closest('[inert]')) return;
    const node = view.state.doc.nodeAt(view.posAtDOM(preview, 0, -1));
    if (!node) return;
    const context = objectCommands(node, target, true);
    if (!context) return;
    return {
        kind: target.dataset.objectEdit === 'picture' ? 'picture' : 'table',
        commands: new Map(context.items.filter(Boolean).map(item => [item.id, item])),
    };
}

export function updateObjectCommands() {
    const context = currentCommands();
    selectedObject?.toggleAttribute('data-picture-selected', context?.kind === 'picture');
    if (!context && !active) return;
    if (active !== context?.kind) {
        active = context?.kind;
        window.CellBridgeRibbon?.context('table', active === 'table');
        window.CellBridgeRibbon?.context('picture', active === 'picture');
    }
    // The table navigation handler closes an unchanged cell edit on click.
    // A changed draft must be applied or discarded before a structural edit.
    const enabled = !view.composing && (drafts.object?.kind === 'text'
        ? cellWritable(drafts.object) && !objectChanged() : editing.canEdit && !drafts.object);
    for (const button of buttons) {
        const command = context?.commands.get(button.id);
        button.disabled = !enabled || !command || Boolean(command.disabled);
        if (command?.reason) button.dataset.reason = command.reason;
        else delete button.dataset.reason;
        button.title = command?.reason ?? command?.label ?? button.getAttribute('aria-label');
        if (command?.submenu) button.setAttribute('aria-haspopup', 'dialog');
        else button.removeAttribute('aria-haspopup');
    }
}

export function bindObjectCommands() {
    const select = event => {
        if (!view || drafts.object?.kind === 'text') return;
        const object = event.target.closest('[data-object-edit]');
        if (selectedObject === object) return;
        selectedObject?.removeAttribute('data-picture-selected');
        selectedObject = object;
        updateObjectCommands();
    };
    controls.editor.addEventListener('focusin', select, true);
    controls.editor.addEventListener('click', select, true);
    window.addEventListener('resize', () => {
        if (active === 'picture' && toolstrip.querySelector('[data-context="picture"]:not([hidden])')) {
            selectedObject?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
        }
    });
    for (const button of buttons) button.addEventListener('click', () => {
        const command = currentCommands()?.commands.get(button.id);
        if (command && !command.disabled && !button.disabled) command.run();
    });
}
