import { drafts, inlineDraft } from '../access.js';
import { model } from '../document/sources.js';
import { view } from '../session.js';

let dirtyBaseline;
let dirtySnapshots = new WeakMap();

export function dirty() {
    const doc = inlineDraft() ? drafts.review.originalState.doc : view?.state.doc;
    if (!doc || doc === model.baseline) return false;
    if (dirtyBaseline !== model.baseline) {
        dirtyBaseline = model.baseline;
        dirtySnapshots = new WeakMap();
    }
    if (!dirtySnapshots.has(doc)) dirtySnapshots.set(doc, !doc.eq(model.baseline));
    return dirtySnapshots.get(doc);
}
