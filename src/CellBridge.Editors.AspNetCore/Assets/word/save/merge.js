import { paragraphText } from '../document/blocks.js';
import { directSpacing, markNames, sameParagraphSettings, sameSpacing, valueMarks } from '../document/format.js';
import { sameNoteAnchors } from '../document/serialization.js';

export function sameMergeAuthority(base, other) {
    return other && base.mergeScope === other.mergeScope && other.canEdit &&
        (base.canReview ?? base.canEdit) === (other.canReview ?? other.canEdit) && !other.trackChanges &&
        other.csrfToken.trim() !== '';
}

export function sameParagraphShape(a, b) {
    return a.source !== null && a.source === b.source && a.style === b.style && a.align === b.align &&
        (a.list ?? null) === (b.list ?? null) && a.readOnly === b.readOnly &&
        (a.readOnlyReason ?? null) === (b.readOnlyReason ?? null) && sameNoteAnchors(a.noteAnchors, b.noteAnchors);
}

function sameRuns(a, b) {
    return a.length === b.length && a.every((run, index) => {
        const other = b[index];
        return run.text === other.text && (run.sourceRun ?? null) === (other.sourceRun ?? null) &&
            markNames.every(name => (run[name] === true) === (other[name] === true)) &&
            valueMarks.every(name => (run[name] ?? null) === (other[name] ?? null));
    });
}

export function mergeParagraphs(snapshot, local, base, fresh, { baseline, reviewsBySource }) {
    if (local.length !== base.paragraphs.length || local.length !== fresh.paragraphs.length ||
        local.length !== baseline.childCount) return null;
    for (const kind of ['revisions', 'comments']) {
        if (JSON.stringify(base[kind] ?? []) !== JSON.stringify(fresh[kind] ?? [])) return null;
    }

    // Source indexes are positional. Text seen at more than one slot can only
    // be carried through when every occurrence stays unchanged.
    const baseText = base.paragraphs.map(paragraphText);
    const localText = local.map(paragraphText);
    const freshText = fresh.paragraphs.map(paragraphText);
    const firstSlots = new Map();
    const ambiguousText = new Set();
    for (const texts of [baseText, localText, freshText]) {
        texts.forEach((value, index) => {
            const firstSlot = firstSlots.get(value);
            if (firstSlot === undefined) firstSlots.set(value, index);
            else if (firstSlot !== index) ambiguousText.add(value);
        });
    }

    const merged = [...fresh.paragraphs];
    let hasLocalEdits = false;
    for (let index = 0; index < local.length; index++) {
        const before = base.paragraphs[index];
        const latest = fresh.paragraphs[index];
        const edited = local[index];
        const block = snapshot.child(index);
        const originalBlock = baseline.child(index);
        if (block.attrs.key !== originalBlock.attrs.key || !sameParagraphShape(edited, before) ||
            !sameParagraphShape(edited, latest)) return null;
        // A peer can change a note body without changing its anchor or the paragraph text.
        if (JSON.stringify(base.layout?.blocks[before.source]?.footnotes ?? []) !==
            JSON.stringify(fresh.layout?.blocks[latest.source]?.footnotes ?? [])) return null;
        const changedLocally = !block.eq(originalBlock) || !sameSpacing(directSpacing(edited), before) ||
            !sameParagraphSettings(edited.settings, before.settings);
        const changedRemotely = !sameSpacing(before, latest) || !sameParagraphSettings(before.settings, latest.settings) ||
            (before.settingLocks ?? 0) !== (latest.settingLocks ?? 0) || !sameRuns(before.runs, latest.runs);
        const guarded = before.readOnly || reviewsBySource.has(before.source) ||
            ambiguousText.has(baseText[index]) || ambiguousText.has(localText[index]) || ambiguousText.has(freshText[index]);
        if ((changedLocally && changedRemotely) || (guarded && (changedLocally || changedRemotely))) return null;
        if (changedLocally) {
            merged[index] = edited;
            hasLocalEdits = true;
        }
    }
    return hasLocalEdits ? merged : null;
}
