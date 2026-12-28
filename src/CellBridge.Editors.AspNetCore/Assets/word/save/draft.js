import { drafts, editing, inlineDraft } from '../access.js';
import { serialize } from '../document/serialization.js';
import { model } from '../document/sources.js';
import { view } from '../session.js';
import { post } from './api.js';
import { dirty } from './changes.js';

export const wordDraft = {
    canRestore: () => editing.allowEditing && editing.mode === 'editing',
    capture() {
        if (!dirty()) return null;
        const base = serialize(model.baseline, model);
        const local = serialize(inlineDraft() ? drafts.review.originalState.doc : view.state.doc, model);
        const positions = new Map(base.map(({ source }, index) => [source, index]));
        const patches = [];
        let from = 0;
        let replacements = [];
        for (const paragraph of local) {
            const index = positions.get(paragraph.source);
            if (index >= from && JSON.stringify(base[index]) === JSON.stringify(paragraph)) {
                if (index > from || replacements.length) patches.push({ from, to: index, paragraphs: replacements });
                from = index + 1;
                replacements = [];
            } else replacements.push(paragraph);
        }
        if (from < base.length || replacements.length) patches.push({ from, to: base.length, paragraphs: replacements });
        return patches.length ? patches : null;
    },
    describe(patches) {
        return patches.map(({ from, to, paragraphs }) => {
            const target = to === from + 1 ? `paragraph ${to}` : `paragraphs ${from + 1} through ${to}`;
            if (!paragraphs.length) return `Remove ${target}.`;
            const heading = from === to ? `Insert at paragraph ${from + 1}` : `Replace ${target}`;
            return `${heading}\n${paragraphs.map(p => p.runs.map(run => run.text).join('')).join('\n')}`;
        }).join('\n\n');
    },
    replay(patches, attempt) {
        const paragraphs = serialize(model.baseline, model);
        for (const { from, to, paragraphs: replacements } of [...patches].reverse()) {
            paragraphs.splice(from, to - from, ...replacements);
        }
        return post(attempt, { paragraphs });
    },
};
