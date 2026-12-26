import { parseAddress } from './addresses.js';
import { updateControls } from './controls.js';
import { updateNotice } from './draft.js';
import { fixFormula, redoButton, saveButton, showFormulaBar, undoButton, valueBar } from './elements.js';
import { clearFilter } from './filter.js';
import { finishEdit } from './formulas.js';
import { positionVisible } from './geometry.js';
import { applyHistory } from './history.js';
import { select } from './selection.js';
import { session } from './session.js';
import { switchSheet } from './sheets.js';
import { cursor, edits } from './state.js';

export function bindSaveControls() {
    document.addEventListener('editorsaveavailabilitychange', () => {
        updateControls();
        updateNotice();
    });

    fixFormula.addEventListener('click', () => {
        const invalid = edits.calculation?.rejected;
        if (!invalid || !finishEdit()) return;
        const position = parseAddress(invalid.address);
        if (!position || !switchSheet(invalid.sheet)) return;
        if (cursor.filterView && !positionVisible(position)) clearFilter();
        select(position);
        showFormulaBar();
        valueBar.focus({ preventScroll: true });
        valueBar.setSelectionRange(valueBar.value.length, valueBar.value.length);
    });

    saveButton.addEventListener('click', () => session.flush({ explicit: true }));
    for (const [button, undoing] of [[undoButton, true], [redoButton, false]]) {
        button.addEventListener('mousedown', event => { if (event.button === 0) event.preventDefault(); });
        button.addEventListener('click', () => applyHistory(undoing));
        button.addEventListener('keydown', event => {
            if (event.defaultPrevented || event.isComposing || event.altKey || !(event.ctrlKey || event.metaKey)) return;
            const key = event.key.toLowerCase();
            if (key !== 'z' && (key !== 'y' || event.shiftKey)) return;
            event.preventDefault();
            applyHistory(key === 'z' && !event.shiftKey);
        });
    }
}
