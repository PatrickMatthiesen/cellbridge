import { directParagraphSettings, directSpacing, markNames, runFields, sameSpacing, valueMarks } from './format.js';
import { schema } from './schema.js';

let nextKey = 0;
let nextOrigin = 0;

export function allocateKey() {
    return ++nextKey;
}

export function nextParagraphAttrs(attrs, style = attrs.style) {
    const settings = directParagraphSettings({ ...attrs.settings, pageBreakBefore: null });
    return { ...attrs, key: allocateKey(), style, layout: null, notes: null, settings, settingLocks: 0, splitFromKey: null };
}

export function originMark(key, previous = null) {
    return schema.marks.origin.create({ key, id: ++nextOrigin, previous });
}

function runMarks(run) {
    return [
        ...markNames.filter(name => run[name] === true).map(name => schema.marks[name].create()),
        ...valueMarks.filter(name => run[name] != null)
            .map(name => schema.marks[name].create({ value: run[name] })),
    ];
}

export function runFormat(marks) {
    return Object.fromEntries(runFields.map(name => {
        const mark = schema.marks[name].isInSet(marks);
        return [name, markNames.includes(name) ? Boolean(mark) : mark?.attrs.value ?? null];
    }));
}

function sourceRunFor(marks, key, sources) {
    let origin = schema.marks.origin.isInSet(marks)?.attrs;
    // A formatting split inherits its original Word run until the new run has been saved.
    while (origin && origin.key === key) {
        if (sources.has(origin.id)) return sources.get(origin.id);
        origin = origin.previous;
    }
    return null;
}

export function runContent(runs, key, sources) {
    return runs.filter(run => run.text.length).map(run => {
        const origin = originMark(key);
        if (run.sourceRun != null) sources?.set(origin.attrs.id, run.sourceRun);
        return schema.text(run.text, [...runMarks(run), origin]);
    });
}

export function serializeRuns(block, saved, sources) {
    const savedRuns = new Map(saved?.runs.map(run => [run.sourceRun, run]));
    const runs = [];
    block.forEach(run => {
        const sourceRun = sourceRunFor(run.marks, block.attrs.key, sources);
        const { highlight, ...format } = runFormat(run.marks);
        const entry = { text: run.text, ...format, sourceRun };
        const original = savedRuns.get(sourceRun);
        // Send an explicit null when clearing a saved mark, including on Undo.
        if (entry.link === null && original?.link == null) delete entry.link;
        if (entry.verticalAlign === null && original?.verticalAlign == null) delete entry.verticalAlign;
        // Undo can remove a direct highlight after it has already been saved.
        if (highlight !== null) entry.highlight = highlight;
        else if (sourceRun !== null && original?.highlight != null) entry.highlight = 'inherit';
        runs.push(entry);
    });
    return runs;
}

export function sameNoteAnchors(left, right) {
    return (left?.length ?? 0) === (right?.length ?? 0) && (!left?.length || left.every(({ kind, id, offset }, index) =>
        kind === right[index].kind && id === right[index].id && offset === right[index].offset));
}

export function makeDocument(paragraphs, { revision, sourceByKey, sourceRuns }) {
    const { layout } = revision;
    const nodes = paragraphs.map(paragraph => {
        const { source, style, align, runs, readOnly, list = null, readOnlyReason = null } = paragraph;
        const key = allocateKey();
        const attrs = {
            key, style, align, list, layout: layout?.blocks[source] ?? null, ...directSpacing(paragraph),
            settings: directParagraphSettings(paragraph.settings), settingLocks: paragraph.settingLocks ?? 0,
        };
        if (source !== null) sourceByKey.set(key, source);
        if (readOnly) return schema.nodes.protected.create({ ...attrs, runs, reason: readOnlyReason });
        if (paragraph.noteAnchors?.length) {
            if (!sameNoteAnchors(paragraph.noteAnchors, attrs.layout?.footnotes)) {
                throw new Error('The note references do not match the document layout.');
            }
            attrs.notes = attrs.layout.footnotes;
        }
        const content = runContent(runs, key, source !== null ? sourceRuns : null);
        return schema.nodes.paragraph.create(attrs, content);
    });
    if (!nodes.length) {
        nodes.push(schema.nodes.paragraph.create({ key: allocateKey() }));
    }
    return schema.nodes.doc.create(null, nodes);
}

export function serialize(doc, { revision, sourceByKey, sourceRuns }) {
    const savedBySource = new Map(revision.paragraphs.map(paragraph => [paragraph.source, paragraph]));
    const paragraphs = [];
    doc.forEach(block => {
        const { key, style, align, list } = block.attrs;
        const source = sourceByKey.get(key) ?? null;
        const splitFrom = source === null ? sourceByKey.get(block.attrs.splitFromKey) : undefined;
        const saved = savedBySource.get(source ?? splitFrom);
        const spacing = directSpacing(block.attrs);
        if (block.type === schema.nodes.protected) {
            paragraphs.push(saved ?? {
                source, style, align, list, runs: block.attrs.runs, readOnly: true,
                readOnlyReason: block.attrs.reason, ...spacing,
            });
            return;
        }
        const runs = serializeRuns(block, saved, sourceRuns);
        // Omitting spacing preserves the saved value. Undo can restore style inheritance.
        if (saved && !sameSpacing(block.attrs, saved) && block.attrs.lineSpacing === null &&
            block.attrs.lineRule === null) spacing.lineRule = 'inherit';
        const settings = directParagraphSettings(block.attrs.settings);
        paragraphs.push({
            source, style, align, runs, readOnly: false, list, readOnlyReason: null, ...spacing,
            ...(settings || saved?.settings ? { settings: settings ?? {} } : {}),
            ...(splitFrom !== undefined ? { splitFrom } : {}),
            ...(block.attrs.notes?.length ? {
                noteAnchors: block.attrs.notes.map(({ kind, id, offset }) => ({ kind, id, offset })),
            } : {}),
        });
    });
    return paragraphs;
}

export function mapSavedSources(snapshot, paragraphs) {
    if (snapshot.childCount !== paragraphs.length) return null;
    const blocks = new Map();
    const runs = new Map();
    for (let index = 0; index < paragraphs.length; index++) {
        const block = snapshot.child(index);
        const { source, readOnly, runs: saved, noteAnchors } = paragraphs[index];
        if (readOnly === block.isTextblock || !readOnly && !sameNoteAnchors(block.attrs.notes, noteAnchors)) return null;
        if (source === null) continue;
        const { key } = block.attrs;
        blocks.set(key, source);
        if (readOnly) continue;
        if (saved.map(run => run.text).join('') !== block.textContent) return null;
        let savedIndex = 0;
        let savedEnd = saved[0]?.text.length ?? 0;
        block.forEach((run, offset) => {
            const origin = schema.marks.origin.isInSet(run.marks);
            if (origin?.attrs.key !== key) return;
            while (savedEnd <= offset) savedEnd += saved[++savedIndex].text.length;
            const sourceRun = saved[savedIndex].sourceRun;
            if (sourceRun != null) runs.set(origin.attrs.id, sourceRun);
        });
    }
    return { blocks, runs };
}
