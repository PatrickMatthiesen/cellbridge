import { tableLayouts } from '../../word-tables.js';
import { validRun } from '../document/format.js';
import { model } from '../document/sources.js';

export function objectProjection(layout, kind, tableParagraph) {
    if (tableParagraph == null) return layout?.picture?.canEdit === true ? layout.picture : null;
    for (const table of tableLayouts(layout?.table))
    for (const row of table.rows) {
        for (const cell of row.cells) {
            const paragraph = cell.paragraphs.find(candidate => candidate.tableParagraph === tableParagraph);
            if (!paragraph) continue;
            if (kind === 'picture') return paragraph.picture?.canEdit === true ? paragraph.picture : null;
            if (paragraph.canEditText !== true || paragraph.runs.some(run => run.link != null)) return null;
            return paragraph.canEditRuns === true && !paragraph.runs.every(validRun) ? null : paragraph;
        }
    }
    return null;
}

export function sameObjectLayout(layout, source) {
    if (source == null || model.reviewsBySource.has(source)) return false;
    const saved = model.revision.layout?.blocks[source];
    return layout === saved || JSON.stringify(layout) === JSON.stringify(saved);
}
