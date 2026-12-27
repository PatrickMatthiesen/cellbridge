import { draftEntry, editChanged, editWorksheet } from './draft.js';
import { entryAt } from './entries.js';
import { indexWorkbook } from './index-workbook.js';
import { cellChanges } from './requests.js';
import { edits, inputState, model } from './state.js';

export const workbookDraft = {
    capture() {
        let pending = edits.pending;
        if (editChanged() && !inputState.edit.header) {
            const sheet = editWorksheet();
            const { address } = inputState.edit;
            if (sheet) {
                pending = new Map(pending);
                const cells = new Map(pending.get(sheet.name));
                cells.set(address, { ...draftEntry(), format: entryAt(sheet, address).format });
                pending.set(sheet.name, cells);
            }
        }
        const changes = cellChanges(pending, model.workbook);
        return changes.length ? changes : null;
    },
    describe(changes) {
        return changes.map(({ sheet, address, value, formula, formatOnly }) => `${sheet}!${address}\n` +
            (formatOnly ? 'Cell formatting changed' : formula && !value.startsWith('=') ? '=' + value : value || '(empty)'))
            .join('\n\n');
    },
    replay(changes, attempt) {
        const { version, csrfToken, history } = model.workbook;
        return attempt.post(async () => indexWorkbook(await model.client.save(version, changes, csrfToken, history ?? undefined)));
    },
};
