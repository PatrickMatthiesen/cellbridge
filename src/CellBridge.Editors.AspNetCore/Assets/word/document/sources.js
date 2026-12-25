import { view } from '../session.js';

// Node keys stay stable in undo history. Word source indexes change after each save.
export const model = {
    baseline: undefined,
    revision: undefined,
    sourceByKey: new Map(),
    sourceRuns: new Map(),
    reviewsBySource: new Map(),
};

export function reviewBlock(key, doc = view.state.doc) {
    let result;
    doc.forEach((block, pos) => {
        if (block.attrs.key === key) result = { block, pos };
    });
    return result;
}

export function keyForSource(source) {
    for (const [key, index] of model.sourceByKey) if (index === source) return key;
}

export function installSources(mapping) {
    model.sourceByKey = mapping.blocks;
    model.sourceRuns = mapping.runs;
}
