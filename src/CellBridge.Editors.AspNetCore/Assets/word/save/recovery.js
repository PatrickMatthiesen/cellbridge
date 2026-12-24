import { drafts, inlineDraft } from '../access.js';
import { authoring, cellEdit, objects, pageFields, pageOptions, review } from '../controls.js';
import { blockText } from '../document/blocks.js';
import { markNames, paragraphMeasures, valueMarks } from '../document/format.js';
import { referenceTitles } from '../document/preview.js';
import { serialize } from '../document/serialization.js';
import { model } from '../document/sources.js';
import { contentsPage, referenceValues } from '../objects/contents-model.js';
import { noteNames } from '../objects/note-model.js';
import { pageOptionLabels } from '../objects/page-fields.js';
import { objectChanged, objectValues } from '../objects/values.js';
import { panelDraft } from '../review/panel.js';
import { suggestedBlocks } from '../review/suggestions.js';
import { sync, view } from '../session.js';
import { tableActionLabel, tableFieldValue, tableProperties } from '../tables/layout.js';
import { styleValues } from '../toolbar/style-fields.js';

function recoveryParagraph(paragraph, index) {
    const heading = 'Paragraph ' + (index + 1);
    if (!paragraph) return heading + ' · No saved paragraph';
    const { style, align, list, runs, lineSpacing, lineRule, lineTwips } = paragraph;
    const details = [style.replace(/^heading(\d)$/, 'heading $1'), align + ' aligned'];
    if (list) details.push(list + ' list');
    if (lineSpacing != null) details.push('line spacing ' + lineSpacing);
    if (lineRule === 'inherit') details.push('inherited line spacing');
    if (lineTwips != null) details.push((lineRule === 'atLeast' ? 'minimum' : 'exact') + ' line spacing ' + lineTwips / 20 + ' pt');
    for (const [name, label] of Object.entries(paragraphMeasures)) {
        const value = paragraph.settings?.[name];
        if (value != null) details.push((label === 'before' || label === 'after' ? 'space ' + label : label + ' indent') + ' ' + value / 20 + ' pt');
    }
    if (paragraph.settings?.pageBreakBefore === true) details.push('page break before');
    if (paragraph.settings?.pageBreakBefore === false) details.push('page break before off');
    return [heading + ' · ' + details.join(', '), ...recoveryRuns(runs)].join('\n');
}

function recoveryRuns(runs) {
    const formattedRuns = [];
    for (const run of runs) {
        const format = markNames.filter(name => run[name]);
        for (const name of valueMarks) {
            if (run[name] != null) format.push(name + ' ' + run[name] + (name === 'size' ? ' pt' : ''));
        }
        if (format.length) formattedRuns.push('  ' + format.join(', ') + ': ' + JSON.stringify(run.text));
    }
    return [runs.map(run => run.text).join('') || '(empty)', ...formattedRuns];
}

function recoverObjectDraft(pending) {
    const { kind, initial, tableParagraph, target, fileSelected, action } = pending;
    if (kind === 'style') {
        return [styleValues(), initial].map(values => [objects.title.textContent,
            ...Object.entries(values).map(([field, value]) => field + ': ' + value)].join('\n'));
    }
    if (kind === 'reference') {
        if (action === 'note') {
            const { reference, insert, offset } = pending;
            const label = noteNames[reference.kind] + (insert ? ' at character ' + (offset + 1) : ' ' + reference.number);
            return [label + '\n' + referenceValues().text, insert ? 'No original note.' : label + '\n' + initial.text];
        }
        const describe = value => {
            if (action === 'caption') return value.prefix + pending.reference.number + value.text;
            return (value.entries ?? [value]).map(entry =>
                `${entry.text} → ${pending.targets.get(entry.target)} · Page ${entry.page ?? contentsPage(entry.target)}`).join('\n') ||
                'No contents entries';
        };
        return [referenceValues(), pending.insert ? { entries: [] } : initial]
            .map(value => (referenceTitles[action] ?? objects.title.textContent) + '\n' + describe(value));
    }
    if (kind === 'pageSetup') {
        if (pending.story) {
            const { input, field } = pending.story;
            return [input.value, initial[field]].map(text => input.getAttribute('aria-label') + ': ' + text);
        }
        const describe = page => ['Page setup (pt)', ...pageFields.map(field =>
            field + ': ' + (Number.isFinite(page[field]) ? page[field] : '(empty)')),
            ...Object.keys(pageOptions).filter(field => field in page).map(field =>
                pageOptionLabels[field] + ': ' + page[field])].join('\n');
        return [describe(objectValues(kind)), describe(initial)];
    }
    const pictureProperties = ({ width, height, alt, name, alignment }) => [
        name != null ? 'Name: ' + (name || '(empty)') : '',
        alignment ? 'Alignment: ' + alignment : '',
        width && height ? `Size: ${width} × ${height} pt` : '',
        `Alternative text: ${alt || '(empty)'}`,
    ].filter(Boolean).join('\n');
    const reselect = 'Keep the original file you selected. Reselect it to restore this edit.';
    const grid = () => `Rows: ${authoring.rows.value || '(empty)'}\nColumns: ${authoring.columns.value || '(empty)'}`;
    const location = pending.offset === 0 ? `Before document block ${pending.anchorIndex + 1}`
        : pending.offset != null ? `In document block ${pending.anchorIndex + 1} at character ${pending.offset + 1}`
        : pending.anchorIndex >= 0 ? `After document block ${pending.anchorIndex + 1}` : 'At the end of the document';
    if (kind === 'text') {
        const heading = `Table paragraph ${tableParagraph + 1}\n`;
        if (pending.rich) {
            return [objectValues(kind).runs, pending.paragraph.runs].map(runs => heading + recoveryRuns(runs).join('\n'));
        }
        return [heading + cellEdit.input.value, heading + initial.text];
    }
    if (kind === 'picture') {
        const location = `Document block ${pending.anchorIndex + 1}` +
            (tableParagraph == null ? '' : `, table paragraph ${tableParagraph + 1}`);
        const heading = fileSelected ? 'Replace picture' : 'Edit picture properties';
        const description = `${heading}\n${location}\n${pictureProperties(objectValues(kind))}`;
        return [fileSelected ? `${description}\n${reselect}` : description,
            `Original picture\n${location}\n${pictureProperties(initial)}`];
    }
    if (kind === 'upload') {
        const { width, height } = pending.image ?? {};
        const local = [`Insert picture\n${location}`, pictureProperties({ width, height, alt: authoring.alt.value })];
        local.push(fileSelected ? reselect : 'Select the original file to insert this picture.');
        return [local.join('\n'), 'No picture inserted at this location.'];
    }
    if (kind === 'insertTable') {
        return [`Insert table\n${location}\n${grid()}`, 'No table inserted at this location.'];
    }
    const { table, row, column, cell } = target;
    const context = `Document block ${pending.anchorIndex + 1}, ${authoring.context.textContent.toLowerCase()}`;
    const local = [tableActionLabel(action), context];
    if (!authoring.grid.hidden) local.push(grid());
    if (!authoring.sizeField.hidden) local.push(`${authoring.sizeLabel.textContent}: ${authoring.size.value || '(empty)'}`);
    if (!authoring.colorField.hidden) local.push(`${authoring.colorLabel.textContent}: ${authoring.color.value}`);
    const original = ['Original table layout', context, `Rows: ${table.rows.length}\nColumns: ${table.columns.length}`];
    if (tableProperties.has(action)) {
        for (const [input, initial] of pending.initialFields) {
            const label = input.id.replace('word-table-', '').replaceAll('-', ' ');
            local.push(`${label}: ${tableFieldValue(input) || '(default)'}`);
            original.push(`${label}: ${initial || '(default)'}`);
        }
    }
    if (cell.rowSpan > 1 || cell.colSpan > 1) original.push(`Cell spans ${cell.rowSpan} rows and ${cell.colSpan} columns.`);
    const savedSize = action === 'rowHeight' ? table.rows[row].heightTwips
        : action === 'columnWidth' ? table.columns[column] : null;
    if (savedSize != null) original.push(`${authoring.sizeLabel.textContent}: ${savedSize / 20}`);
    return [local.join('\n'), original.join('\n')];
}

export function recoveryReport() {
    const local = [];
    const comparison = [];
    const latest = Boolean(sync.recoveryParagraphs && !drafts.object && !drafts.review && !drafts.comment);
    if (view && model.baseline) {
        const doc = inlineDraft() ? drafts.review.originalState.doc : view.state.doc;
        const before = new Map(model.baseline.children.map((block, index) => [block.attrs.key, { block, index }]));
        const attempted = sync.uncertainDocument && new Map(sync.uncertainDocument.children.map(block => [block.attrs.key, block]));
        const paragraphs = serialize(doc, model);
        const saved = latest ? sync.recoveryParagraphs : model.revision.paragraphs;
        doc.forEach((block, _, index) => {
            const original = before.get(block.attrs.key);
            before.delete(block.attrs.key);
            const sent = attempted?.get(block.attrs.key);
            attempted?.delete(block.attrs.key);
            if (original && block.eq(original.block) && (!attempted || sent && block.eq(sent))) return;
            local.push(recoveryParagraph(paragraphs[index], index));
            comparison.push(original ? recoveryParagraph(saved[original.index], original.index) : 'Inserted paragraph · No original paragraph');
        });
        for (const { index } of before.values()) {
            local.push('Removed paragraph ' + (index + 1));
            comparison.push(recoveryParagraph(saved[index], index));
        }
        sync.uncertainDocument?.forEach((block, _, index) => {
            if (attempted.has(block.attrs.key) && !before.has(block.attrs.key)) {
                local.push('Removed locally added paragraph ' + (index + 1));
                comparison.push('No original paragraph for this insertion.');
            }
        });
        if (inlineDraft()) {
            const proposed = serialize(view.state.doc, model);
            local.push('Suggested text\n' + suggestedBlocks(view.state.doc)
                .map((_, index) => recoveryParagraph(proposed[drafts.review.index + index], drafts.review.index + index)).join('\n\n'));
            comparison.push('Text before the suggestion\n' + drafts.review.originals.map(blockText).join('\n'));
        }
        if (panelDraft() && review.input.value) {
            local.push('Review draft\n' + review.input.value);
            comparison.push('No saved review draft.');
        }
    }
    if (drafts.object && (drafts.object.kind === 'insertTable' || drafts.object.insert || objectChanged())) {
        const [edits, original] = recoverObjectDraft(drafts.object);
        local.push(edits);
        comparison.push(original);
    }
    return { local: local.join('\n\n'), comparison: comparison.join('\n\n'), latest };
}
