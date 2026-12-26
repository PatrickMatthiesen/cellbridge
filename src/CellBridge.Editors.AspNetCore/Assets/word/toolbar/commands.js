import { drafts } from '../access.js';
import { controls, toolstrip } from '../controls.js';
import {
    adjustParagraphIndent, changeParagraph, clearFormatting, formatCommand, insertPageBreak, listCommand,
    markCommand, toggleScript,
} from '../document/commands.js';
import { typography } from '../document/format.js';
import { applyHistory } from '../save/undo.js';
import { view } from '../session.js';
import { toggleCellMark } from '../tables/cells.js';
import { formatPainter, paintSelection, toggleFormatPainter } from './painter.js';
import { stepFontSize, updateToolbar } from './toolbar.js';

function bindCommand(button, command) {
    button.addEventListener('click', event => {
        command();
        if (event.detail > 0 || button.disabled) (drafts.object?.rich ?? view).focus();
    });
}

export function bindToolbarCommands() {
    toolstrip.addEventListener('mousedown', event => {
        if (event.button === 0 && event.target.closest('button')) event.preventDefault();
    });
    for (const button of [controls.undo, controls.redo]) {
        button.addEventListener('mousedown', event => { if (event.button === 0) event.preventDefault(); });
    }
    bindCommand(controls.undo, () => applyHistory(true));
    bindCommand(controls.redo, () => applyHistory(false));
    controls.painter.addEventListener('click', toggleFormatPainter);
    controls.editor.addEventListener('pointerup', event => {
        if (formatPainter && event.button === 0) paintSelection();
    });
    bindCommand(controls.clear, () => clearFormatting(view.state, view.dispatch));
    bindCommand(controls.grow, () => stepFontSize(true));
    bindCommand(controls.shrink, () => stepFontSize(false));
    bindCommand(controls.bullet, () => listCommand('bullet')(view.state, view.dispatch));
    bindCommand(controls.ordered, () => listCommand('ordered')(view.state, view.dispatch));
    bindCommand(controls.decreaseIndent, () => adjustParagraphIndent(-1));
    bindCommand(controls.increaseIndent, () => adjustParagraphIndent(1));
    controls.pageBreak.addEventListener('click', () => {
        if (insertPageBreak(view.state, view.dispatch)) view.focus();
    });
    for (const button of controls.marks) bindCommand(button, () => {
        if (drafts.object?.rich) toggleCellMark(button.dataset.mark);
        else markCommand(button.dataset.mark)(view.state, view.dispatch);
    });
    for (const button of controls.scripts) bindCommand(button, () => toggleScript(button.id));
    for (const button of controls.alignments) bindCommand(button, () => changeParagraph('align', button.dataset.align));
    controls.color.addEventListener('input', () => {
        controls.color.parentElement.style.setProperty('--text-color', controls.color.value);
    });
    for (const name of typography) {
        const control = controls[name];
        control.addEventListener('change', () => {
            const value = control.value ? (name === 'size' ? Number(control.value) : control.value) : null;
            const { state } = view;
            formatCommand({ [name]: value })(state, view.dispatch);
            // Resetting a selection of different inherited fonts or sizes changes no marks.
            if (state === view.state) updateToolbar();
        });
    }
}
