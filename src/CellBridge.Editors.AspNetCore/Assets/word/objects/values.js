import { drafts } from '../access.js';
import { authoring, cellEdit, objects, pageFields, pageInputs, pageOptions } from '../controls.js';
import { serializeRuns } from '../document/serialization.js';
import { tableFieldsChanged, tableProperties } from '../tables/layout.js';
import { styleChanges, styleValues } from '../toolbar/style-fields.js';
import { referenceValues } from './contents-model.js';

export function objectValues(kind) {
    if (kind === 'style') return styleValues();
    if (kind === 'reference') return referenceValues();
    if (kind === 'pageSetup') {
        const story = drafts.object?.story;
        if (story) return { ...drafts.object.initial, [story.field]: story.input.value };
        const page = Object.fromEntries(pageFields.map(field => [field, pageInputs[field].valueAsNumber]));
        for (const [field, input] of Object.entries(pageOptions)) {
            if (!input.disabled) page[field] = field === 'columns' ? Number(input.value)
                : input.type === 'number' ? input.valueAsNumber
                : input.type === 'checkbox' ? input.checked : input.value;
        }
        return page;
    }
    if (kind === 'text') {
        const { rich, paragraph, sources } = drafts.object;
        return rich ? { runs: serializeRuns(rich.state.doc.firstChild, paragraph, sources) } : { text: cellEdit.input.value };
    }
    return pictureValues(drafts.object.picture);
}

export function pictureValues(picture) {
    const number = input => input.value === '' ? '' : String(input.valueAsNumber);
    const values = { width: number(objects.width), height: number(objects.height), alt: objects.alt.value };
    if (picture.canEditName === true) values.name = objects.name.value;
    if (picture.canEditAlignment === true) values.alignment = objects.alignment.value;
    return values;
}

export function objectChanged() {
    if (drafts.object.kind === 'style') return Object.keys(styleChanges(drafts.object.initial, styleValues())).length > 0;
    if (drafts.object.kind === 'reference') return JSON.stringify(referenceValues()) !== JSON.stringify(drafts.object.initial);
    if (drafts.object.rich) return !drafts.object.rich.state.doc.eq(drafts.object.initial);
    if (drafts.object.authoring) {
        if (drafts.object.kind === 'upload') return Boolean(drafts.object.fileSelected || authoring.alt.value);
        if (drafts.object.kind === 'layout')
            return tableProperties.has(drafts.object.action) ? tableFieldsChanged(drafts.object) : Boolean(drafts.object.action);
        return authoring.rows.value !== '3' || authoring.columns.value !== '3';
    }
    const values = objectValues(drafts.object.kind);
    return Boolean(drafts.object.fileSelected) ||
        Object.entries(drafts.object.initial).some(([field, initial]) => values[field] !== initial);
}

export function objectDraftHasEdits() {
    return drafts.object.kind === 'layout' ? tableFieldsChanged(drafts.object) : objectChanged();
}
