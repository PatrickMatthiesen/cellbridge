import { selectedCellElement } from './cell-range.js';
import { byId, canvas, fields, lineStyleButton, linkButton, notesField, objects } from './dom.js';
import { changedDialogFields, lineStyleValues } from './drafts.js';
import { renderDrawing } from './drawing.js';
import { transformEdit } from './geometry.js';
import { canOpenSlidePanel, mayAuthor } from './guards.js';
import { bindToolbarMenuTrigger, commandModifier } from './menus.js';
import { boundsKeys, canStyleOutline, canTransform, emuPerPoint, insertion, validLineSize } from './shapes.js';
import { drafts, interaction, model, saveState, selection } from './state.js';
import { updateDraftWarning } from './status.js';

// Match Workbook's raw address checks. URL parsing alone drops empty userinfo.
export function safeWebAddress(value) {
    if (typeof value !== 'string' || value.length > 4096 ||
        /[\\\s\x00-\x1f\x7f-\x9f<>"\u202a-\u202e\u2066-\u2069]|%(?![\da-f]{2})/i.test(value)) return false;
    const authority = /^https?:\/\/([^/?#]+)/i.exec(value)?.[1];
    if (!authority || authority.includes('@')) return false;
    try {
        const url = new URL(value);
        return Boolean(url.hostname && !url.username && !url.password);
    } catch {
        return false;
    }
}

export function outlineStyleLabel(shape) {
    return shape.drawing.geometry === 'line' ? 'Line style' : 'Outline style';
}

export function createDialogs({ runEdit }) {
    const linkDialog = byId('slide-link-dialog');
    const linkUrl = byId('slide-link-url');
    const openLink = byId('slide-link-open');
    const objectBoundsDialog = byId('object-bounds-dialog');
    const lineStyleDialog = byId('line-style-dialog');
    const lineFields = lineStyleDialog.querySelector('form').elements;

    function updateLinkShortcut() {
        const { label, aria } = window.CellBridgeCommands?.linkShortcut ?? {
            label: commandModifier === 'Meta+' ? '⌘+K' : 'Ctrl+K', aria: 'Control+k Meta+k',
        };
        linkButton.title = 'Insert or edit hyperlink (' + label + ')';
        linkButton.setAttribute('aria-keyshortcuts', aria);
    }

    function openLinkEditor(anchor) {
        if (linkButton.disabled || interaction.composingField || notesField.compositionSlide != null || !canOpenSlidePanel()) return;
        const url = safeWebAddress(selection.shape.link) ? selection.shape.link : '';
        byId('slide-link-heading').textContent = url ? 'Edit hyperlink' : 'Insert hyperlink';
        linkUrl.value = url;
        byId('slide-link-actions').hidden = !url;
        if (url) openLink.href = url;
        else openLink.removeAttribute('href');
        openLinkDialog(anchor, { shape: selection.shape.id, url });
        linkUrl.select();
    }

    function linkEdit({ shape, url }, submitter) {
        if (submitter?.value === 'remove' && url && linkUrl.value === url) return { kind: 'removeHyperlink', shape };
        if (!safeWebAddress(linkUrl.value)) return 'Enter a full HTTP or HTTPS address without credentials, up to 4,096 characters.';
        return linkUrl.value === url ? null : { kind: 'setHyperlink', shape, text: linkUrl.value };
    }

    function openLineStyleEditor(shape, anchor = objects.get(shape)) {
        if (!canStyleOutline(shape) || !canOpenSlidePanel()) return;
        const initial = lineStyleValues(shape.drawing);
        byId('line-style-heading').textContent = outlineStyleLabel(shape);
        byId('line-arrowheads').hidden = shape.drawing.geometry !== 'line';
        lineFields.dash.options[0].hidden = initial.dash !== '';
        for (const [name, value] of Object.entries(initial)) lineFields.namedItem(name).value = value;
        previewLineStyle(shape);
        openLineStyleDialog(anchor, { shape, initial });
        lineStyleButton.setAttribute('aria-expanded', String(lineStyleDialog.open && anchor === lineStyleButton));
    }

    function previewLineStyle(shape) {
        const original = shape.drawing;
        const dash = lineFields.dash.value;
        const drawing = {
            geometry: 'line', stroke: original.stroke ?? 'currentColor',
            strokeWidth: Math.max(0, Math.min(8, lineFields.width.valueAsNumber || 0)),
            dash, customDash: dash ? null : original.customDash,
            head: original.geometry === 'line' ? lineFields.head.value : 'none',
            tail: original.geometry === 'line' ? lineFields.tail.value : 'none',
        };
        byId('line-color-hint').textContent = original.stroke ? 'Use Shape outline to change the line color.' :
            'This line has no color. Choose a color in Shape outline to make it visible.';
        const preview = renderDrawing({ drawing, width: 240, height: 0 });
        byId('line-style-sample').replaceChildren(...preview.children);
    }

    function lineStyleEdit({ shape, initial }) {
        const width = lineFields.width.valueAsNumber;
        if (!Number.isFinite(width) || width < 0 || width > 1584) return 'Enter a width from 0 to 1,584 points.';
        const lineStyle = {};
        if (width !== initial.width) lineStyle.width = width;
        for (const key of shape.drawing.geometry === 'line' ? ['dash', 'head', 'tail'] : ['dash']) {
            const value = lineFields.namedItem(key).value;
            if (value && value !== initial[key]) lineStyle[key] = value;
        }
        return Object.keys(lineStyle).length ? { kind: 'lineStyle', shape: shape.id, lineStyle } : null;
    }

    function openObjectBoundsEditor(shape) {
        if (!canOpenSlidePanel()) return;
        const movable = canTransform(shape, 'move'), resizable = canTransform(shape, 'e');
        const fields = objectBoundsDialog.querySelector('form').elements;
        const initial = {};
        for (const key of boundsKeys) {
            const field = fields.namedItem(key);
            const available = key === 'x' || key === 'y' ? movable : resizable;
            field.disabled = field.labels[0].hidden = !available;
            // Five decimal places distinguish single EMUs. Never submit rounded, untouched fields.
            field.value = available ? Number(shape[key].toFixed(5)) : '';
            if (available) initial[key] = field.valueAsNumber;
        }
        byId('grouped-size-hint').hidden = !shape.groupPath || !resizable;
        openObjectBoundsDialog(objects.get(shape), { shape, initial });
    }

    function objectBoundsEdit({ shape, initial }) {
        const values = [...objectBoundsDialog.querySelectorAll('input:enabled')].map(field => [field.name, field.valueAsNumber]);
        if (values.some(([, value]) => !Number.isFinite(value))) return 'Enter a number in every field.';
        if (!objects.has(shape)) return 'The object changed. Reopen Size and position to continue.';
        const bounds = Object.fromEntries(values.filter(([key, value]) => value !== initial[key]));
        const edit = transformEdit(shape, bounds);
        if (!edit) return null;
        const { x, y, width, height } = { ...shape, ...bounds };
        if (shape.drawing?.geometry === 'line') {
            if (!validLineSize(width, height))
                return 'Enter nonnegative dimensions with at least one positive line dimension.';
        } else if ([bounds.width, bounds.height].some(value => value * emuPerPoint <= .5))
            return 'Enter a positive width and height large enough to save in PowerPoint.';
        // Validate the package coordinate range and the projected slide bounds.
        const { a, b, c, d } = shape.groupMatrix ?? { a: 1, b: 0, c: 0, d: 1 };
        const limit = Math.max(model.deck.width, model.deck.height) * 64;
        const localCoordinates = shape.groupPath ? [width, height] : [x, y, width, height];
        if (localCoordinates.some(value => value * emuPerPoint < -2147483648 || value * emuPerPoint > 2147483647) ||
            Math.abs(x) + Math.abs(a * width) + Math.abs(c * height) > limit ||
            Math.abs(y) + Math.abs(b * width) + Math.abs(d * height) > limit)
            return 'Use a smaller position or size within the slide editor’s limits.';
        return edit;
    }

    function updateAuthoringDialog() {
        const { dialog, inputs, buttons, saving } = drafts.authoring;
        const locked = !mayAuthor() || Boolean(saving);
        for (const input of inputs) {
            if (input.matches('select, input[type="color"]')) {
                input.disabled = locked || input.id === 'shape-fill' && byId('shape-type').value === 'textBox';
            } else input.readOnly = locked;
        }
        for (const button of buttons) button.disabled = Boolean(saving || button.value !== 'cancel' && locked);
        for (const group of dialog.querySelectorAll('fieldset')) group.disabled = locked;
        dialog.querySelector('[data-table-picker] [role="grid"]')?.toggleAttribute('inert', locked);
    }

    function bindAuthoringDialog(dialog, getEdit, draftFields) {
        const form = dialog.querySelector('form');
        const inputs = [...form.querySelectorAll('input, select, textarea')];
        const buttons = form.querySelectorAll('.dialog-actions button');
        const values = () => (draftFields ?? inputs.filter(input => !input.closest('[hidden]'))).map(input => [input, input.value]);
        form.querySelector('button[value="cancel"]').addEventListener('click', () => {
            if (!drafts.authoring?.saving && !saveState.authoring) dialog.close();
        });
        const message = document.createElement('p');
        message.className = 'dialog-error';
        message.setAttribute('role', 'status');
        form.querySelector('.dialog-actions').before(message);
        for (const type of ['input', 'change']) form.addEventListener(type, updateDraftWarning);
        form.addEventListener('submit', async event => {
            event.preventDefault();
            const draft = drafts.authoring;
            if (draft?.dialog !== dialog || !dialog.open || draft.saving || !mayAuthor() || event.isComposing || !form.reportValidity()) return;
            if (draft.slide !== model.deck.slides[model.index] || draft.number !== model.index ||
                draft.shape && draft.shape !== selection.shape) {
                message.textContent = 'The selection changed. Return to the original slide and object or cancel this edit.';
                return;
            }
            const edit = draft.getEdit(event.submitter);
            if (edit === null) {
                dialog.close();
                return;
            }
            if (typeof edit === 'string') {
                message.textContent = edit;
                return;
            }
            draft.saving = true;
            draft.submitted = values();
            updateAuthoringDialog();
            message.textContent = 'Saving…';
            try {
                const saved = await runEdit(edit);
                if (drafts.authoring !== draft) return;
                if (saved) {
                    draft.saved = true;
                    if (insertion.includes(edit.kind)) draft.anchor = objects.get(selection.shape) ?? draft.anchor;
                    if (dialog === linkDialog && draft.anchor instanceof HTMLTextAreaElement)
                        draft.anchor = fields.get(selection.paragraph) ?? draft.anchor;
                    dialog.close();
                } else message.textContent = byId('notice').hidden ? 'The command was not saved.' : byId('message').textContent;
            } finally {
                if (drafts.authoring === draft) {
                    draft.saving = false;
                    updateAuthoringDialog();
                }
            }
        });
        dialog.addEventListener('cancel', event => {
            if (saveState.authoring || drafts.authoring?.saving) event.preventDefault();
        });
        dialog.addEventListener('close', () => {
            if (drafts.authoring?.dialog !== dialog || dialog.open) return;
            if (!drafts.authoring.saved) {
                for (const [field, value] of drafts.authoring.initial) field.value = value;
            }
            const { anchor } = drafts.authoring;
            drafts.authoring = undefined;
            updateDraftWarning();
            if (!window.CellBridgePanel.redirected(dialog) &&
                (document.activeElement === document.body || dialog.contains(document.activeElement))) {
                const target = anchor.isConnected ? anchor : selectedCellElement() ?? objects.get(selection.shape) ?? canvas;
                target.focus({ preventScroll: true });
            }
        });
        return (anchor, command, options = {}) => {
            if (!mayAuthor() || !anchor || !canOpenSlidePanel()) return;
            const modal = dialog.id === 'slide-link-dialog';
            const docked = options.docked ?? (!modal && dialog.id !== 'table-dialog');
            if (docked && window.CellBridgeSidePanel?.isOpen()) {
                if (!window.CellBridgeSidePanel.close({ restoreFocus: false })) return;
            }
            const heading = dialog.querySelector('h2')?.textContent?.trim() || 'Properties';
            drafts.authoring = { dialog, anchor, inputs, buttons, initial: values(), getEdit: submitter => getEdit(command, submitter),
                slide: model.deck.slides[model.index], number: model.index, shape: command && selection.shape };
            message.textContent = '';
            updateAuthoringDialog();
            const draft = drafts.authoring;
            const opened = window.CellBridgePanel.open(dialog, anchor, {
                docked,
                modal,
                id: docked ? 'slides-' + dialog.id : undefined,
                title: docked ? heading : undefined,
                side: canvas.contains(anchor) ? 'right' : 'bottom',
                avoid: dialog === lineStyleDialog ? () => objects.get(draft.shape)?.getBoundingClientRect() : undefined,
                keepOpen: () => draft.saving || changedDialogFields(draft.initial),
            });
            if (opened === false) {
                drafts.authoring = undefined;
                updateDraftWarning();
                return;
            }
            const gridCell = dialog.id === 'table-dialog' && !docked ? dialog.querySelector('.editor-size-grid [tabindex="0"]') : null;
            (gridCell ?? inputs.find(input => !input.disabled))?.focus({ preventScroll: true });
        };
    }

    for (const field of [lineFields.head, lineFields.tail]) {
        for (const type of ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow'])
            field.add(new Option(type[0].toUpperCase() + type.slice(1), type));
    }
    const openLineStyleDialog = bindAuthoringDialog(lineStyleDialog, lineStyleEdit);
    bindToolbarMenuTrigger(lineStyleButton, event => {
        event.preventDefault();
        openLineStyleEditor(selection.shape, lineStyleButton);
    });
    lineStyleDialog.addEventListener('close', () => {
        if (!lineStyleDialog.open) lineStyleButton.setAttribute('aria-expanded', 'false');
    });
    lineStyleDialog.addEventListener('input', () => previewLineStyle(drafts.authoring.shape));
    const openObjectBoundsDialog = bindAuthoringDialog(objectBoundsDialog, objectBoundsEdit);
    const openLinkDialog = bindAuthoringDialog(linkDialog, linkEdit);
    document.addEventListener('editorcommandschemechange', updateLinkShortcut);
    updateLinkShortcut();
    linkButton.addEventListener('click', () => openLinkEditor(fields.get(selection.paragraph) ?? linkButton));
    linkUrl.addEventListener('input', () => {
        byId('slide-link-actions').hidden = linkUrl.value !== openLink.getAttribute('href');
        linkDialog.querySelector('.dialog-error').textContent = '';
    });

    return { openLinkEditor, openLineStyleEditor, openObjectBoundsEditor, updateAuthoringDialog, bindAuthoringDialog };
}
