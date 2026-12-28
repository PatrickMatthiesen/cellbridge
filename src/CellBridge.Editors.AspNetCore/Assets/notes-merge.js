function lines(text) {
    return text.match(/[^\n]*\n|[^\n]+$/gu) ?? [];
}

function changes(base, edited) {
    let start = 0;
    while (start < base.length && base[start] === edited[start]) start++;
    let baseEnd = base.length;
    let editedEnd = edited.length;
    while (baseEnd > start && editedEnd > start && base[baseEnd - 1] === edited[editedEnd - 1]) {
        baseEnd--;
        editedEnd--;
    }
    if (baseEnd === start && editedEnd === start) return [];
    if (baseEnd === start || editedEnd === start)
        return [{ start, end: baseEnd, lines: edited.slice(start, editedEnd) }];

    // Myers diff over the changed middle. Bound both the trace size and line comparisons.
    const trace = [];
    let previous = new Map([[1, start]]);
    let comparisons = 0;
    for (let distance = 0; distance <= 512; distance++) {
        const row = new Map();
        trace.push(previous);
        for (let diagonal = -distance; diagonal <= distance; diagonal += 2) {
            const from = predecessor(previous, diagonal, distance);
            let x = previous.get(from) + (from < diagonal ? 1 : 0);
            let y = x - diagonal;
            while (x < baseEnd && y < editedEnd) {
                if (++comparisons > 2000000) return null;
                if (base[x] !== edited[y]) break;
                x++;
                y++;
            }
            row.set(diagonal, x);
            if (x === baseEnd && y === editedEnd) return recoverChanges(trace, x, y, edited);
        }
        previous = row;
    }
    return null;
}

function predecessor(row, diagonal, distance) {
    if (diagonal === -distance ||
        (diagonal !== distance && row.get(diagonal - 1) < row.get(diagonal + 1))) return diagonal + 1;
    return diagonal - 1;
}

function recoverChanges(trace, x, y, edited) {
    const edits = [];
    for (let distance = trace.length - 1; distance > 0; distance--) {
        const diagonal = x - y;
        const from = predecessor(trace[distance], diagonal, distance);
        const baseStart = trace[distance].get(from);
        const editedStart = baseStart - from;
        const insertion = from > diagonal;
        edits.push({ start: baseStart, end: baseStart + (insertion ? 0 : 1),
            lines: insertion ? [edited[editedStart]] : [] });
        x = baseStart;
        y = editedStart;
    }

    const hunks = [];
    for (const edit of edits.reverse()) {
        const last = hunks.at(-1);
        if (last?.end === edit.start) {
            last.end = edit.end;
            last.lines.push(...edit.lines);
        } else {
            hunks.push(edit);
        }
    }
    return hunks;
}

function applyChanges(base, edits, start, end) {
    const parts = [];
    for (const edit of edits) {
        parts.push(base.slice(start, edit.start).join(''), edit.lines.join(''));
        start = edit.end;
    }
    parts.push(base.slice(start, end).join(''));
    return parts.join('');
}

function overlaps(left, right) {
    if (left.start === left.end && right.start === right.end) return left.start === right.start;
    return left.start < right.end && right.start < left.end;
}

export function mergeNote(baseText, localText, savedText) {
    if (localText === savedText || baseText === savedText) return { text: localText };
    if (baseText === localText) return { text: savedText };

    const base = lines(baseText);
    const local = changes(base, lines(localText));
    const saved = changes(base, lines(savedText));
    if (!local || !saved) return { tooComplex: true };

    const merged = [];
    const conflicts = [];
    let l = 0;
    let s = 0;
    while (l < local.length || s < saved.length) {
        const left = local[l];
        const right = saved[s];
        if (left && right && overlaps(left, right)) {
            const start = Math.min(left.start, right.start);
            let end = Math.max(left.end, right.end);
            const localStart = l++;
            const savedStart = s++;
            // Include every edit that intersects this region, including chains of overlaps.
            while (local[l]?.start < end || saved[s]?.start < end) {
                if (local[l]?.start < end) end = Math.max(end, local[l++].end);
                if (saved[s]?.start < end) end = Math.max(end, saved[s++].end);
            }
            const localText = applyChanges(base, local.slice(localStart, l), start, end);
            const savedText = applyChanges(base, saved.slice(savedStart, s), start, end);
            if (localText === savedText) merged.push({ start, end, lines: [localText] });
            else conflicts.push({ start, end, base: base.slice(start, end).join(''), local: localText, saved: savedText });
        } else if (!right || (left && (left.start < right.start ||
            (left.start === right.start && left.end <= right.end)))) {
            merged.push(left);
            l++;
        } else {
            merged.push(right);
            s++;
        }
    }
    return conflicts.length ? { conflicts } : { text: applyChanges(base, merged, 0, base.length) };
}
