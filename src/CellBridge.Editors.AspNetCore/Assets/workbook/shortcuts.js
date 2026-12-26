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
    undoButton.addEventListener('click', () => applyHistory(true));
    redoButton.addEventListener('click', () => applyHistory(false));
}
