import { canManageSheet, isContextMenuKey, selectionTarget, sheetNavigationReason } from './actions.js';
import { gridRange, parseAddress, rangeLabel } from './addresses.js';
import { selectChart } from './charts.js';
import { updateControls, updateSheetActions, updateValueBar } from './controls.js';
import { setNotice } from './draft.js';
import {
    addSheetButton, autoSumButton, editor, element, extendButton, fillDown, fillRight,
    findBar, findButton, functionButton, functionPanel, grid, nameBox, namesButton, placeholder,
    sheetMenuButton, sheetNameApply, sheetNameCancel, sheetNameForm, sheetNameInput, sheetNameMessage,
    sheetPicker, showFormulaBar, sortAscending, sortDescending, tabs, toolbar, valueBar
} from './elements.js';
import { readOnlySheet } from './entries.js';
import { indexMatches } from './find-index.js';
import { finishEdit, formulaOperand, isFormulaSheetControl, updateFormulaHelp } from './formulas.js';
import { anchorAt, bounds, hasVisibleSelection, positionVisible, reconcileSelection } from './geometry.js';
import { closeWorksheetContextMenu, sizeSheet } from './grid-view.js';
import { resolveNamedRange } from './names.js';
import { conditionalStats } from './paint.js';
import { renderGrid, renderSelection, reveal, updateActiveDescendant } from './render.js';
import { cancelFillDrag, select, setExtending, showSelection } from './selection.js';
import { formulaHelp } from './session.js';
import { authoring, cursor, gesture, inputState, model, submission, transfer } from './state.js';

let commands;

const sheetNameLabel = element('sheet-name-label');

const worksheetHelp = element('worksheet-help');

const workbookToolHelp = element('workbook-tool-help');

function updateTabEdges() {
    tabs.toggleAttribute('data-clipped-start', tabs.scrollLeft > 1);
    tabs.toggleAttribute('data-clipped-end', tabs.scrollLeft + tabs.clientWidth < tabs.scrollWidth - 1);
}

function revealCurrentTab() {
    const currentTab = tabs.querySelector('[aria-pressed="true"]');
    if (!currentTab) return;
    const strip = tabs.getBoundingClientRect();
    const tab = currentTab.getBoundingClientRect();
    if (tab.left < strip.left) tabs.scrollLeft += tab.left - strip.left;
    else if (tab.right > strip.right) tabs.scrollLeft += tab.right - strip.right;
    updateTabEdges();
}

export function tabFor(name) {
    return [...tabs.children].find(button => button.textContent === name);
}

function renderTabs() {
    const names = model.workbook.sheets.map(worksheet => worksheet.name);
    const buttons = Array.from(tabs.children);
    if (buttons.length !== names.length || buttons.some((button, index) => button.textContent !== names[index])) {
        tabs.replaceChildren(...names.map(name => {
            const button = document.createElement('button');
            button.type = 'button';
            button.textContent = name;
            button.title = name;
            button.addEventListener('pointerdown', event => {
                if (event.button === 0 && formulaOperand()) event.preventDefault();
            });
            button.addEventListener('click', () => switchSheet(name, true));
            button.addEventListener('dblclick', () => openSheetName(name, button));
            button.addEventListener('contextmenu', event => openSheetMenu(name, button, event));
            button.addEventListener('keydown', event => {
                if (isContextMenuKey(event)) openSheetMenu(name, button, event);
                else if (event.key === 'F2' && !event.isComposing && canManageSheet(name)) {
                    event.preventDefault();
                    openSheetName(name, button);
                }
            });
            return button;
        }));
        sheetPicker.replaceChildren(...names.map(name => new Option(name, name)));
    }
    sheetPicker.parentElement.hidden = names.length < 2;
    sheetPicker.value = model.sheet?.name ?? '';
    for (const button of tabs.children) {
        button.setAttribute('aria-pressed', button.textContent === model.sheet?.name);
        button.setAttribute('aria-keyshortcuts', 'F2 Shift+F10 ContextMenu');
    }
    revealCurrentTab();
}

function openSheetMenu(name, anchor, event) {
    if (!sheetNameForm.hidden || !canManageSheet(name) || !window.CellBridgeMenu || !finishEdit()) return;
    if (anchor === sheetMenuButton && anchor.getAttribute('aria-expanded') === 'true') {
        window.CellBridgeMenu.close(true);
        return;
    }
    window.CellBridgeMenu.open({
        anchor, event, label: 'Actions for ' + name,
        items: sheetActions(name, anchor),
        onClose: () => sheetMenuButton.setAttribute('aria-expanded', 'false')
    });
    if (anchor === sheetMenuButton && window.CellBridgeMenu.isOpen) anchor.setAttribute('aria-expanded', 'true');
}

export function sheetActions(name, anchor) {
    const index = model.workbook.sheets.findIndex(sheet => sheet.name === name);
    const canDelete = model.workbook.sheets.length > 1;
    const move = (direction, disabled, reason) => ({
        id: 'moveSheet-' + direction, label: 'Move ' + direction, direction, disabled,
        title: disabled ? reason : undefined,
        run() {
            if (activateSheetCommandTarget(name)) void commands.runStructure({ kind: 'moveSheet', sheet: name, range: 'A1', type: direction });
        }
    });
    return [
        { id: 'renameSheet', label: 'Rename worksheet', run: () => openSheetName(name, anchor) },
        { id: 'duplicateSheet', label: 'Duplicate worksheet', run: () => duplicateSheet(name) },
        move('left', index <= 0, 'Already the first worksheet.'),
        move('right', index >= model.workbook.sheets.length - 1, 'Already the last worksheet.'),
        null,
        { id: 'deleteSheet', label: 'Delete worksheet', destructive: true, disabled: !canDelete,
            title: canDelete ? undefined : 'Keep at least one visible worksheet.',
            run: () => {
                if (model.workbook.sheets.length < 2 || !activateSheetCommandTarget(name)) return;
                commands.openStructure('deleteSheet', selectionTarget(), { anchor });
            } }
    ];
}

function duplicateSheet(sheet) {
    if (!activateSheetCommandTarget(sheet)) return;
    const names = new Set(model.workbook.sheets.map(tab => tab.name.toLowerCase()));
    for (let index = 2; ; index++) {
        const suffix = ' (' + index + ')';
        const stem = sheet.slice(0, 31 - suffix.length).replace(/[\uD800-\uDBFF]$/, '').trimEnd();
        const name = stem + suffix;
        if (!names.has(name.toLowerCase())) {
            void commands.runStructure({ kind: 'duplicateSheet', sheet, range: 'A1', name });
            return;
        }
    }
}

export function openSheetName(name, anchor, { kind = 'renameSheet', value = name, message = '' } = {}) {
    if (!canManageSheet(name) || !finishEdit()) return;
    authoring.sheetNameTarget = { name, anchor, kind };
    sheetNameLabel.textContent = kind === 'renameSheet' ? 'Rename worksheet' : 'Name the new worksheet';
    sheetNameApply.textContent = kind === 'addSheet' ? 'Add' : kind === 'duplicateSheet' ? 'Duplicate' : 'Rename';
    sheetNameInput.value = value;
    sheetNameInput.removeAttribute('aria-invalid');
    sheetNameMessage.textContent = message;
    sheetNameForm.hidden = false;
    updateSheetActions();
    sheetNameInput.focus({ preventScroll: true });
    sheetNameInput.select();
}

export function closeSheetName(restoreFocus = false) {
    const target = authoring.sheetNameTarget;
    authoring.sheetNameTarget = undefined;
    sheetNameForm.hidden = true;
    updateSheetActions();
    if (restoreFocus) (target?.anchor.isConnected ? target.anchor : tabFor(target?.name))?.focus({ preventScroll: true });
}

function activateSheetCommandTarget(name) {
    return canManageSheet(name) && finishEdit() && (model.sheet.name === name || switchToSheet(name));
}

function sheetNameError(name, originalName) {
    if (!name || name.length > 31) return 'Enter a worksheet name with 1 to 31 characters.';
    if (/[:\\/?*\[\]]|\p{Cc}/u.test(name) || name.startsWith("'") || name.endsWith("'")) {
        return 'Names cannot contain : \\ / ? * [ ] or start or end with an apostrophe.';
    }
    if (/^History$/i.test(name)) return 'Excel reserves History as a worksheet name.';
    if (model.workbook.sheets.some(sheet => sheet.name !== originalName && sheet.name.toLowerCase() === name.toLowerCase())) {
        return 'A worksheet already has that name.';
    }
}

export function refreshSheet(refreshViewport) {
    formulaHelp?.closePanel();
    functionButton.disabled = !model.sheet || !formulaHelp;
    transfer.pasteTextTarget = undefined;
    closeWorksheetContextMenu();
    cancelFillDrag();
    gesture.dragging = false;
    gesture.pressedLink = undefined;
    setExtending(false);
    grid.hidden = !model.sheet;
    placeholder.hidden = Boolean(model.sheet);
    placeholder.textContent = 'This workbook has no worksheets in the supported range.';
    valueBar.disabled = nameBox.disabled = extendButton.disabled = element('expand-formula').disabled = !model.sheet;
    if (!model.sheet) {
        fillRight.disabled = fillDown.disabled = autoSumButton.disabled = sortAscending.disabled = sortDescending.disabled = true;
        nameBox.value = valueBar.value = element('cell-state').textContent = '';
        element('summary').textContent = element('summary').title = '';
        findBar.hidden = true;
        findButton.setAttribute('aria-expanded', 'false');
    }
    grid.setAttribute('aria-label', model.sheet ? 'Worksheet ' + model.sheet.name : 'Worksheet');
    grid.setAttribute('aria-readonly', readOnlySheet(model.sheet));
    const toolHelp = model.sheet && readOnlySheet(model.sheet) ? 'This sheet is view only.' : '';
    workbookToolHelp.hidden = !toolHelp;
    workbookToolHelp.textContent = toolHelp;
    if (!refreshViewport) {
        conditionalStats.clear();
        sizeSheet();
    }
    const previous = cursor.active;
    if (model.sheet) reconcileSelection();
    if (refreshViewport) refreshViewport();
    else indexMatches();
    renderTabs();
    renderSelection(true);
    if (cursor.active !== previous && hasVisibleSelection()) reveal(cursor.active, !refreshViewport);
    else renderGrid(!refreshViewport);
    if (refreshViewport) updateActiveDescendant();
    updateValueBar();
    updateFormulaHelp();
}

export function switchSheet(name, canPick = false) {
    if (sheetNavigationReason()) return false;
    if (model.sheet?.name === name) return true;
    if (!model.workbook.sheets.some(worksheet => worksheet.name === name)) return false;
    if (canPick && formulaOperand()) {
        switchReferenceSheet(name);
        return true;
    }
    if (!finishEdit()) return false;
    if (!sheetNameForm.hidden) closeSheetName();
    return switchToSheet(name);
}

export function switchToSheet(name, view) {
    const nextSheet = model.workbook.sheets.find(worksheet => worksheet.name === name);
    if (!nextSheet) return false;
    cursor.filterView = undefined;
    cursor.selectedChart = undefined;
    model.sheet = nextSheet;
    cursor.active = view?.active ?? { row: 0, column: 0 };
    cursor.end = view?.end ?? cursor.active;
    grid.scrollTo(view?.left ?? 0, view?.top ?? 0);
    setNotice();
    refreshSheet();
    updateControls();
    return true;
}

export function followInternalLink(link) {
    if (!finishEdit() || !switchSheet(link.targetSheet)) return;
    inputState.leaveGrid = false;
    select(link.target);
    grid.focus({ preventScroll: true });
}

function switchReferenceSheet(name) {
    if (!inputState.edit.originView) {
        inputState.edit.originView = { active: cursor.active, end: cursor.end, left: grid.scrollLeft, top: grid.scrollTop };
    }
    const { selectionStart, selectionEnd, selectionDirection } = inputState.edit.input;
    if (inputState.edit.input === editor) {
        inputState.edit.input = valueBar;
        valueBar.value = inputState.edit.value;
        editor.hidden = true;
    }
    if (name === inputState.edit.sheet) {
        switchToSheet(name, inputState.edit.originView);
        inputState.edit.originView = undefined;
    } else {
        switchToSheet(name);
    }
    showFormulaBar();
    valueBar.focus({ preventScroll: true });
    valueBar.setSelectionRange(selectionStart, selectionEnd, selectionDirection);
    updateFormulaHelp();
}

export function goToRange(cells, sheet) {
    if (authoring.applying || !finishEdit() || (sheet && sheet !== model.sheet.name && !switchSheet(sheet))) return;
    if (cursor.selectedChart) selectChart();
    inputState.leaveGrid = false;
    setNotice();
    // Keep explicitly entered hidden coordinates available for row and column sizing.
    const namedPosition = position => positionVisible(position) ? anchorAt(position) : position;
    cursor.active = namedPosition(cells[0]);
    cursor.end = namedPosition(cells.at(-1));
    if (sheet && (cursor.active !== cells[0] || cursor.end !== cells.at(-1))) {
        // A merged corner must not silently change a named rectangle.
        cursor.end = { ...cells.at(-1), rangeOrigin: cells[0] };
    }
    showSelection(cursor.active);
    grid.focus({ preventScroll: true });
}

const invalidRange = 'Enter a defined name or a cell or range within ' + gridRange + ', such as B2 or A1:C10.';

export function inWorksheetTools(target) {
    return toolbar.contains(target) || worksheetHelp.contains(target) || functionButton.contains(target) ||
        functionPanel.contains(target) || target?.closest('.editor-command-trigger, .editor-presence, .editor-history, #cell-note');
}

export function bindSheets(handlers) {
    commands = handlers;
    // Some browsers blur the editor without focusing the button that was pressed.
    document.querySelector('.editor-presence')?.addEventListener('pointerdown', event => {
        if (inputState.edit) event.preventDefault();
    });
    addSheetButton.addEventListener('click', () => {
        const sheet = model.sheet?.name;
        if (!activateSheetCommandTarget(sheet)) return;
        let index = 1;
        while (sheetNameError('Sheet' + index)) index++;
        void commands.runStructure({ kind: 'addSheet', sheet, range: 'A1', name: 'Sheet' + index });
    });
    sheetMenuButton.addEventListener('click', () => openSheetMenu(model.sheet?.name, sheetMenuButton));
    sheetNameCancel.addEventListener('click', () => closeSheetName(true));
    sheetNameForm.addEventListener('keydown', event => {
        if (event.key === 'Escape' && !event.isComposing && !authoring.applying) {
            event.preventDefault();
            closeSheetName(true);
        }
    });
    sheetNameInput.addEventListener('input', () => {
        sheetNameInput.removeAttribute('aria-invalid');
        sheetNameMessage.textContent = '';
    });
    sheetNameForm.addEventListener('submit', event => {
        event.preventDefault();
        const sheet = authoring.sheetNameTarget?.name;
        if (!canManageSheet(sheet)) return;
        const { kind } = authoring.sheetNameTarget;
        const name = sheetNameInput.value.trim();
        const error = sheetNameError(name, kind === 'renameSheet' ? sheet : undefined);
        if (error) {
            sheetNameInput.setAttribute('aria-invalid', 'true');
            sheetNameMessage.textContent = error;
            sheetNameInput.focus({ preventScroll: true });
        } else if (kind === 'renameSheet' && name === sheet) {
            closeSheetName(true);
        } else if (activateSheetCommandTarget(sheet)) {
            void commands.runStructure({ kind, sheet, range: 'A1', name }, { nameForm: true });
        }
    });

    sheetPicker.addEventListener('change', () => {
        if (!switchSheet(sheetPicker.value, true)) sheetPicker.value = model.sheet?.name ?? '';
    });
    document.addEventListener('pointerdown', event => {
        inputState.openingReferencePicker = event.target === sheetPicker && isFormulaSheetControl(sheetPicker);
    }, { capture: true });
    for (const target of [tabs, sheetPicker]) {
        target.addEventListener('focusout', event => {
            const next = event.relatedTarget;
            if (inputState.edit && next !== inputState.edit.input && !isFormulaSheetControl(next) && !inWorksheetTools(next)) finishEdit();
        });
    }
    tabs.addEventListener('scroll', updateTabEdges, { passive: true });
    new ResizeObserver(revealCurrentTab).observe(tabs);

    extendButton.addEventListener('click', () => {
        if (extendButton.disabled || !finishEdit()) return;
        setExtending(!cursor.extending);
        grid.focus({ preventScroll: true });
    });

    nameBox.addEventListener('focus', () => nameBox.select());
    nameBox.addEventListener('blur', event => {
        if (event.relatedTarget?.closest('.editor-command-panel, .editor-command-trigger')) return;
        nameBox.removeAttribute('aria-invalid');
        if (submission.notice === invalidRange) setNotice();
        // Selection changes already updated the toolbar and summary. Only the
        // name box kept the typed text while it had focus.
        if (model.sheet) nameBox.value = rangeLabel(bounds());
    });
    nameBox.addEventListener('keydown', event => {
        if (!event.isComposing && event.altKey && event.key === 'ArrowDown') {
            event.preventDefault();
            namesButton.click();
            return;
        }
        if (event.isComposing || !['Enter', 'Escape'].includes(event.key)) return;
        event.preventDefault();
        if (event.key === 'Enter') {
            const name = resolveNamedRange(nameBox.value.trim());
            const cells = name?.cells ?? nameBox.value.split(':').map(parseAddress);
            if (cells.length > 2 || cells.some(cell => !cell)) {
                nameBox.setAttribute('aria-invalid', 'true');
                setNotice(invalidRange);
                nameBox.select();
                return;
            }
            return goToRange(cells, name?.sheet);
        }
        grid.focus({ preventScroll: true });
    });
}
