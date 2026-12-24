import { columnCount, rowCount } from './addresses.js';
import { editor, element, formulaReferences, functionButton, functionPanel, grid } from './elements.js';
import { displayDate } from './format.js';
import { frozenColumns, frozenRows, headerWidth, headingHeight, leftOf, topOf } from './geometry.js';
import { cursor, model } from './state.js';

export let formulaHelp;
export let session;

export function startSession({ functionTarget, insertFunction, dirty, save, recoveryReport }) {
    formulaHelp = window.CellBridgeWorkbookFormulas?.create({
        popup: element('formula-help'),
        button: functionButton,
        panel: functionPanel,
        functionTarget,
        insertFunction,
        displayDate,
        referenceLayer: formulaReferences,
        referenceBounds({ top, left, bottom, right }) {
            if (top >= rowCount || left >= columnCount) return;
            return {
                top: topOf(top), left: leftOf(left),
                width: leftOf(Math.min(right + 1, columnCount)) - leftOf(left),
                height: topOf(Math.min(bottom + 1, rowCount)) - topOf(top)
            };
        },
        clipEditor(input) {
            if (input !== editor) return;
            const rect = grid.getBoundingClientRect();
            return {
                top: rect.top + grid.clientTop + (cursor.active.row < frozenRows ? headingHeight : topOf(frozenRows)),
                left: rect.left + grid.clientLeft + (cursor.active.column < frozenColumns ? headerWidth : leftOf(frozenColumns)),
                right: rect.left + grid.clientLeft + grid.clientWidth,
                bottom: rect.top + grid.clientTop + grid.clientHeight
            };
        }
    });

    session = window.CellBridgeSession({
        dirty, save, recovery: recoveryReport,
        downloadVersion: () => model.workbook?.version,
    });
}
