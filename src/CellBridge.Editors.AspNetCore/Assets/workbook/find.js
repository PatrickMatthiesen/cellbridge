import { address, atIndex, positionIndex } from './addresses.js';
import { record } from './cells.js';
import { showReplace, updateFindControls } from './controls.js';
import { setNotice } from './draft.js';
import {
    element, findBar, findButton, findNext, findPrevious, findText, grid, replaceAll, replaceButton,
    replaceResult, replaceRow, toggleReplace
} from './elements.js';
import {
    entryAt, inputIsNumber, isEditedNumber, originalEntry, readOnlyCell, readOnlySheet, sameValue
} from './entries.js';
import { findPattern, indexMatches, matchIndexes, matches, updateMatchHighlights } from './find-index.js';
import { finishEdit, finishSelectionEdit } from './formulas.js';
import { cellLengthLimit, changeLimit, requestLimit, requestLimitMessage } from './limits.js';
import { select } from './selection.js';
import { cursor, model } from './state.js';

const replaceText = element('replace-text');

export function openFind(replace = false) {
    if (!model.sheet || !finishEdit()) return;
    findBar.hidden = false;
    findButton.setAttribute('aria-expanded', 'true');
    showReplace(replace && !readOnlySheet(model.sheet));
    indexMatches();
    findCell(1, true);
    findText.focus();
    findText.select();
}

function closeFind() {
    findBar.hidden = true;
    findButton.setAttribute('aria-expanded', 'false');
    updateMatchHighlights([]);
    grid.focus({ preventScroll: true });
}

function findCell(direction, includeActive = false) {
    if (!model.sheet || !finishEdit()) return;
    if (!matches.size) {
        updateFindControls();
        return;
    }
    const start = positionIndex(cursor.active);
    const threshold = start + Number(direction > 0 ? !includeActive : includeActive);
    let low = 0;
    let high = matchIndexes.length;
    while (low < high) {
        const middle = Math.floor((low + high) / 2);
        if (matchIndexes[middle] < threshold) low = middle + 1;
        else high = middle;
    }
    const offset = direction > 0 ? low % matchIndexes.length : (low + matchIndexes.length - 1) % matchIndexes.length;
    select(atIndex(matchIndexes[offset]));
}

function replaceMatches(all) {
    if (!model.sheet || readOnlySheet(model.sheet) || !finishSelectionEdit() || !matches.size) return;
    const pattern = findPattern('giu');
    const replacement = replaceText.value;
    const changes = [];
    let skipped = 0;
    let characters = 0;
    for (const index of all ? matchIndexes : [positionIndex(cursor.active)]) {
        const key = address(atIndex(index));
        const entry = entryAt(model.sheet, key);
        if (readOnlyCell(model.sheet, key) || entry.formula) {
            skipped++;
            continue;
        }
        // Check growth before allocating a potentially large repeated replacement.
        const count = entry.value.match(pattern)?.length ?? 0;
        const length = entry.value.length + count * (replacement.length - findText.value.length);
        if (length > cellLengthLimit) {
            setNotice('Replacement would exceed 32,767 characters in ' + key + '. Nothing was replaced.');
            return;
        }
        const value = entry.value.replace(pattern, () => replacement);
        if (value === entry.value) continue;
        const next = { value, formula: false, numeric: (entry.numeric || !isEditedNumber(entry.value)) &&
            inputIsNumber(model.sheet, key, value) };
        if (!sameValue(next, originalEntry(model.sheet, key))) characters += value.length;
        if (characters > requestLimit) {
            setNotice('This replacement is too large for one save. Replace fewer cells.');
            return;
        }
        changes.push({ address: key, entry: next });
        if (changes.length > 2 * changeLimit) {
            setNotice(requestLimitMessage);
            return;
        }
    }
    setNotice();
    if (!record(changes)) return;
    if (!all) findCell(1);
    replaceResult.textContent = 'Changed ' + changes.length + (changes.length === 1 ? ' cell.' : ' cells.') +
        (skipped ? ' Skipped ' + skipped + '.' : '');
}

export function bindFind() {
    findButton.addEventListener('click', () => findBar.hidden ? openFind() : closeFind());
    toggleReplace.addEventListener('click', () => showReplace(replaceRow.hidden));
    replaceButton.addEventListener('click', () => replaceMatches(false));
    replaceAll.addEventListener('click', () => replaceMatches(true));
    findText.addEventListener('input', () => {
        indexMatches();
        findCell(1, true);
    });
    findPrevious.addEventListener('click', () => findCell(-1));
    findNext.addEventListener('click', () => findCell(1));
    element('find-close').addEventListener('click', closeFind);
    findBar.addEventListener('keydown', event => {
        if (event.isComposing) return;
        if (event.key === 'Escape') {
            event.preventDefault();
            closeFind();
        } else if (event.target === findText && event.key === 'Enter') {
            event.preventDefault();
            findCell(event.shiftKey ? -1 : 1);
        } else if (event.target === replaceText && event.key === 'Enter') {
            event.preventDefault();
            if (!replaceButton.disabled) replaceMatches(false);
            else findCell(1);
        }
    });
}
